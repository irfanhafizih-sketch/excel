"""报表本的底稿（都隐藏）。取_…：逐格引用录入本，不做跨文件运算；_应收、_应付：每个单位的余额、账龄、发票；_月：十二个月的合计。
看得见的报表只用这里的名称算。名称的范围只到用到的那一行，空白行不算。"""
from openpyxl.workbook.defined_name import DefinedName
from lay import *
from sty import *
NO = {KH: '客', GY: '供', XS: '销', CG: '购', ZJ: '资', XP: '开', JP: '收', SJ: '税'}          # 名称的前缀
MIR = {KH: '取_客户', GY: '取_供应商', XS: '取_销售', CG: '取_采购', ZJ: '取_资金', XP: '取_销票', JP: '取_进票', SJ: '取_税票'}
HB = '取_基础'


class Book:
    def __init__(s, wb, ext):
        s.wb, s.ext, s.L = wb, ext, {}

    def src(s, sheet, ref):
        return f"'[1]{sheet}'!{ref}" if s.ext else f'{sheet}!{ref}'

    def name(s, n, ref):
        assert n not in s.wb.defined_names, n; s.wb.defined_names[n] = DefinedName(n, attr_text=ref)

    def hidden(s, name, note):
        ws = s.wb.create_sheet(name); ws.sheet_state = 'hidden'; ws['A1'].value = note; return ws


def mirror(bk, sh, cols, cap):
    """cols：(名称, 表头, 种类, 录入本的键或 函数(v, r))　n 数字、t 文字、f 本地公式、i 单位序（不算的行＝-1，不会被当成没登记的）"""
    p, ws = NO[sh], bk.hidden(MIR[sh], '算到第几行'); k = T0 + LEDGERS.index(sh); end = BOUND + 4; L = bk.L[sh] = {'有': 'A', **{c[0]: CL(i) for i, c in enumerate(cols, 2)}}
    for a, v in dict(A2='录入本用到第几行', A3='取数上限', B1='=MIN($B$2,$B$3)', B2=f'=MAX(0,N({bk.src(LK, f"$B${k}")}))', B3=f'=COUNT($A$5:$A${end})', D2='录入本能算的行', E2=f'=N({bk.src(LK, f"$C${k}")})', D3='这里取到的行', E3=f'=COUNTIF($A$5:$A${end},">0")',
                     G1='不要改。行数不够：选最后一整行复制，往下粘贴').items():
        ws[a].value = v
    head(ws, 'A4', '有' if VALID[sh] == '有' else '日期')
    for n, h, *_ in cols:
        head(ws, f'{L[n]}4', h)
    for n, c in L.items():
        bk.name(f'{p}_{n}' if n != '有' or VALID[sh] == '有' else f'{p}_日', f'{MIR[sh]}!${c}$5:INDEX({MIR[sh]}!${c}$5:${c}${end},MAX(1,{MIR[sh]}!$B$1))')
    for r in range(T0, T0 + cap):
        ws[f'A{r}'].value = f'=IF(ROW()-4>$B$2,0,N({bk.src(sh, C[sh][VALID[sh]] + str(r))}))'; v = {n: f'${c}{r}' for n, c in L.items()}
        for n, _, kind, x in cols:
            s = None if kind == 'f' else bk.src(sh, f'{C[sh][x]}{r}')
            ws[f'{L[n]}{r}'].value = '=' + x(v, r) if kind == 'f' else f'=IF($A{r}=0,"",TRIM({s}&""))' if kind == 't' else f'=IF($A{r}=0,{-1 if kind == "i" else 0},N({s}))'
    return L


YM = ('ym', '年月', 'f', lambda v, r: f'IF({v["有"]}=0,0,YEAR({v["有"]})*100+MONTH({v["有"]}))')


def goods(sh, k, who, lo, hi):
    clean = lambda x: f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"*","×"),"?","？"),"~","～")'
    return [('dx', '单位序', 'i', 'dx'), ('单', '单号', 't', '单号'), ('品', '产品名称', 't', '品名'), ('规', '规格', 't', '规格'), ('位', '单位', 't', '单位'), ('数', '数量', 'n', '数量'), ('价', '单价', 'n', '单价'), ('额', '金额', 'n', '额'), ('票', '要票的金额', 'n', '票额'), YM,
            ('对', '对账单', 'f', lambda v, r: f'IF(AND({v["dx"]}={who},{v["有"]}>={lo},{v["有"]}<={hi}),{v["有"]}*10^5+ROW()-4,0)'),
            ('键', '品名｜规格｜单位', 'f', lambda v, r: f'IF({v["有"]}=0,"",LEFT({clean(v["品"] + "&" + chr(34) + "|" + chr(34) + "&" + v["规"] + "&" + chr(34) + "|" + chr(34) + "&" + v["位"])},250))'),
            ('首', '第一次出现在第几行', 'f', lambda v, r: f'IF({v["有"]}=0,0,MATCH({v["键"]},{k}_键,0))'),
            ('排', '排行用', 'f', lambda v, r: f'IF({v["首"]}<>ROW()-4,"",IF(COUNTIFS({k}_首,{v["首"]},{k}_日,">="&期起,{k}_日,"<="&期止)=0,"",ROUND(SUMIFS({k}_额,{k}_首,{v["首"]},{k}_日,">="&期起,{k}_日,"<="&期止),2)-ROW()/10^9))')]


def bases(bk):
    """取_基础：账户、类别、其他往来、公司设置"""
    ws = bk.hidden(HB, '取数表：基础资料（逐格引用录入本）'); c = 1; at = bk.at = {}; head(ws, 'A4', '序')
    for i in range(max(BN.values())):
        ws[f'A{T0 + i}'].value = i + 1
    for n, k, kind in (('账户表', '账户', 't'), ('账户类', '账类', 't'), ('账户期初', '账初', 'n'), ('账户启用', '账启', 'n'), ('类别表', '类别', 't'), ('类别性', '类性', 't'), ('他表', '他名', 't'), ('他类', '他类', 't'), ('他期初', '他初', 'n'), ('他备注', '他备', 't')):
        c += 1; L = at[n] = CL(c); head(ws, f'{L}4', n)
        for r in range(T0, T0 + BN[k]):
            s = bk.src(JC, f'{B[k]}{r}'); ws[f'{L}{r}'].value = f'=TRIM({s}&"")' if kind == 't' else f'=N({s})'
        bk.name(n, f'{HB}!${L}${T0}:${L}${T0 + BN[k] - 1}')
    c += 1; L = at['类别码'] = CL(c); head(ws, f'{L}4', '类别码')
    for r in range(T0, T0 + N_LB):
        x = f'{at["类别性"]}{r}'; ws[f'{L}{r}'].value = f'=IF({x}="收入",1,IF({x}="支出",2,IF({x}="内部转账",3,0)))'
    bk.name('类别码', f'{HB}!${L}${T0}:${L}${T0 + N_LB - 1}')
    c += 1; L = at['支出序'] = CL(c); head(ws, f'{L}4', '第几个支出类别')                 # 收支报表、任意时间段：支出类别照基础资料的次序排
    for r in range(T0, T0 + N_LB):
        x = at['类别码']; ws[f'{L}{r}'].value = f'=IF(AND({x}{r}=2,{at["类别表"]}{r}<>""),COUNTIFS({x}${T0}:{x}{r},2,{at["类别表"]}${T0}:{at["类别表"]}{r},"?*"),0)'
    bk.name('支出序', f'{HB}!${L}${T0}:${L}${T0 + N_LB - 1}')
    c += 2; L, V = CL(c), CL(c + 1); head(ws, f'{L}4', '公司设置'); head(ws, f'{V}4', '内容')
    for i, (k, t, *_) in enumerate(PARAM):
        s = bk.src(LK, f'$B${LK0 + i}'); ws[f'{L}{T0 + i}'].value = t; ws[f'{V}{T0 + i}'].value = f'=N({s})' if k == '启用' else f'=TRIM({s}&"")'; bk.name({'启用': '启用日'}.get(k, '司_' + k), f'{HB}!${V}${T0 + i}')
    r = T0 + len(PARAM) + 1
    for n, t, f in (('末录日', '录入本最后一笔是哪天', '=MAX(启用日,销_日,购_日,资_日,开_日,收_日,税_日)'), ('年度', '看哪一年', f'=IF(N({HOME}!$C$4)>0,{HOME}!$C$4,YEAR(末录日))'),
                    ('期起', '从哪天', f'=IF(N({HOME}!$C$5)>0,INT({HOME}!$C$5),MAX(启用日,DATE(年度,1,1)))'), ('期止', '到哪天', f'=MAX(期起,IF(N({HOME}!$C$6)>0,INT({HOME}!$C$6),IF(年度=YEAR(末录日),末录日,DATE(年度,12,31))))'),
                    ('录_错', '录入本 ※ 几行', '=' + '+'.join(f'N({bk.src(LK, f"$D${T0 + i}")})' for i in range(len(LEDGERS))) + f'+N({bk.src(LK, "$B$15")})'), ('录_醒', '录入本 △ 几行', '=' + '+'.join(f'N({bk.src(LK, f"$E${T0 + i}")})' for i in range(len(LEDGERS)))),
                    ('录_漏', '录入本没有公式的行', '=' + '+'.join(f'N({bk.src(LK, f"$G${T0 + i}")})' for i in range(len(LEDGERS))))):
        ws[f'{L}{r}'].value, ws[f'{V}{r}'].value = t, f; bk.name(n, f'{HB}!${V}${r}'); r += 1
    # 每个账户：到「期止」的余额，首页用
    c += 3; L = at['账余'] = CL(c); head(ws, f'{L}4', '账户余额')
    for r in range(T0, T0 + N_ACC):
        i = r - 4; ws[f'{L}{r}'].value = f'=IF({at["账户表"]}{r}="",0,ROUND(IF({at["账户启用"]}{r}<=期止,{at["账户期初"]}{r},0)+SUMIFS(资_收,资_户,{i},资_日,"<="&期止)-SUMIFS(资_支,资_户,{i},资_日,"<="&期止),2))'
    bk.name('账户余额', f'{HB}!${L}${T0}:${L}${T0 + N_ACC - 1}')
    for n, sh, k in (('选客户', KH, '名'), ('选供应商', GY, '名')):
        q = bk.L[sh][k]; bk.name(n, f'{MIR[sh]}!${q}$5:INDEX({MIR[sh]}!${q}$5:${q}${BOUND + 4},MAX(1,{MIR[sh]}!$B$1))')
    L = at['账户表']; rg = f'{HB}!${L}${T0}:${L}${T0 + N_ACC - 1}'; bk.name('选账户', f'{HB}!${L}${T0}:INDEX({rg},MAX(1,IFERROR(LOOKUP(1,0/({rg}<>""),ROW({rg}))-{T0 - 1},1)))')


PCOL = ['dx', '名', '期初', '期票', '账期', '前增', '前收', '初', '增', '收', '末', 's30', 's60', 's90', 'b1', 'b2', 'b3', 'b4', '超', '近增', '近收', '前需', '前开', '票初', '票需', '票开', '票末', '不票', '张', '近票', '排', '票排']


def parties(bk, sheet, sh, g, side, cap):
    """每个单位一行，最后一行是「没登记的」。side 1 客户（收入减应收）、2 供应商（支出减应付）"""
    p, a, k, man = NO[sh], '客' if side == 1 else '供', NO[g], '开' if side == 1 else '收'; plus, minus = ('支', '收') if side == 1 else ('收', '支')
    ws = bk.hidden(sheet, f'每个{sh}一行；只算有名称的'); X = {n: CL(i) for i, n in enumerate(PCOL, 1)}; n = cap + 1; bk.P = getattr(bk, 'P', {}); bk.P[side] = (sheet, n)
    for q, c in X.items():
        head(ws, f'{c}4', q); bk.name(f'{sheet[1:]}_{q}', f'{sheet}!${c}$5:${c}${4 + n}')
    for i in range(1, n + 1):
        r = 4 + i; v = {q: f'${c}{r}' for q, c in X.items()}; d = v['dx']; last = i == n; on = lambda f: f'=IF({v["名"]}="",0,ROUND({f},2))'
        sg = lambda c, cond: f'SUMIFS({k}_{c},{k}_dx,{d},{cond.format(p=k)})'; pay = lambda cond: f'SUMIFS(资_{minus},资_{a},{d},{cond.format(p="资")})-SUMIFS(资_{plus},资_{a},{d},{cond.format(p="资")})'
        fp = lambda c, cond: f'SUMIFS({man}_{c},{man}_dx,{d},{cond.format(p=man)})+SUMIFS(税_{c},税_dx,{d},税_向,{side},{cond.format(p="税")})'
        PRE, CUR = '{p}_日,"<"&期起', '{p}_日,">="&期起,{p}_日,"<="&期止'; AGE = lambda x, y: '{p}_日,">"&(期止-' + str(x) + '),{p}_日,"<="&(期止-' + str(y) + ')'
        ix = lambda q: f'N(INDEX({MIR[sh]}!${bk.L[sh][q]}$5:${bk.L[sh][q]}${BOUND + 4},{i}))'
        F = {'dx': 0 if last else i, '名': f'※没登记的{sh}' if last else f'=INDEX({MIR[sh]}!${bk.L[sh]["名"]}$5:${bk.L[sh]["名"]}${BOUND + 4},{i})&""', '期初': 0 if last else '=' + ix('期初'), '期票': 0 if last else '=' + ix('期票'),
             '账期': '' if last else f'=INDEX({MIR[sh]}!${bk.L[sh]["账期"]}$5:${bk.L[sh]["账期"]}${BOUND + 4},{i})&""', '前增': on(sg('额', PRE)), '前收': on(pay(PRE)), '初': on(f'{v["期初"]}+{v["前增"]}-{v["前收"]}'), '增': on(sg('额', CUR)), '收': on(pay(CUR)), '末': on(f'{v["初"]}+{v["增"]}-{v["收"]}'),
             's30': on(sg('额', AGE(30, 0))), 's60': on(sg('额', AGE(60, 30))), 's90': on(sg('额', AGE(90, 60))), 'b1': on(f'MAX(0,MIN({v["末"]},{v["s30"]}))'), 'b2': on(f'MAX(0,MIN({v["末"]}-{v["b1"]},{v["s60"]}))'), 'b3': on(f'MAX(0,MIN({v["末"]}-{v["b1"]}-{v["b2"]},{v["s90"]}))'), 'b4': on(f'MAX(0,{v["末"]}-{v["b1"]}-{v["b2"]}-{v["b3"]})'),
             '超': '' if last else f'=IF(OR({v["名"]}="",NOT(ISNUMBER(-{v["账期"]}))),"",ROUND(MAX(0,{v["末"]}-MAX(0,SUMIFS({k}_额,{k}_dx,{d},{k}_日,">"&(期止-VALUE({v["账期"]})),{k}_日,"<="&期止))),2))',
             '近增': f'=IF(AND({v["前增"]}=0,{v["增"]}=0),0,SUMPRODUCT(MAX(({k}_dx={d})*({k}_日<=期止)*{k}_日)))', '近收': f'=IF(AND({v["前收"]}=0,{v["收"]}=0),0,SUMPRODUCT(MAX((资_{a}={d})*(资_日<=期止)*资_日)))' if not last else '=0',
             '前需': on(sg('票', PRE)), '前开': on(fp('额', PRE)), '票初': on(f'{v["期票"]}+{v["前需"]}-{v["前开"]}'), '票需': on(sg('票', CUR)), '票开': on(fp('额', CUR)), '票末': on(f'{v["票初"]}+{v["票需"]}-{v["票开"]}'), '不票': on(f'{v["增"]}-{v["票需"]}'), '张': on(fp('张', CUR)),
             '近票': f'=IF(AND({v["前开"]}=0,{v["票开"]}=0),0,MAX(SUMPRODUCT(MAX(({man}_dx={d})*({man}_日<=期止)*{man}_日)),SUMPRODUCT(MAX((税_dx={d})*(税_向={side})*(税_日<=期止)*税_日))))',
             '排': f'=IF(AND({v["初"]}=0,{v["增"]}=0,{v["收"]}=0,{v["末"]}=0),"",{v["末"]}-{i}/10^7)', '票排': f'=IF(AND({v["票初"]}=0,{v["票需"]}=0,{v["票开"]}=0,{v["票末"]}=0,{v["不票"]}=0),"",{v["票末"]}-{i}/10^7)'}
        if last:
            for q in ('前收', '收'):
                F[q] = 0                                                     # 资金台帐里没选客户的收支是费用，不算「没登记」
            F['近收'] = 0
            if side == 2:                                                    # 没选供应商的进项发票是费用发票，不冲「没登记的供应商」
                F.update({'前开': 0, '票开': 0, '张': 0, '近票': 0})
        for q, c in X.items():
            ws[f'{c}{r}'].value = F[q]


def ranks(bk, cap):
    """收支报表、任意时间段：客户、供应商照金额从大到小排（只算收入、支出，不含内部转账）。Y＝看的那一年，D＝任意时间段"""
    ws = bk.hidden('_排', '客户收款、供应商付款的排名'); yr = '资_ym,">"&(年度*100),资_ym,"<="&(年度*100+12)'; dy = '资_日,">="&段起,资_日,"<="&段止'
    for c, (n, side, m, a, cond) in enumerate((('排_客年', 1, '收', '客', yr), ('排_供年', 2, '支', '供', yr), ('排_客段', 1, '收', '客', dy), ('排_供段', 2, '支', '供', dy)), 1):
        L = CL(c); k = cap[KH if side == 1 else GY]; head(ws, f'{L}4', n); nm = f'INDEX({bk.P[side][0][1:]}_名,{{}})'; bk.name(n, f'_排!${L}$5:${L}${4 + k}')
        for i in range(1, k + 1):
            w = f'资_{a},{i},{cond},资_性,"<>3"'; ws[f'{L}{4 + i}'].value = f'=IF({nm.format(i)}="","",IF(COUNTIFS({w},资_{m},"<>0")=0,"",ROUND(SUMIFS(资_{m},{w}),2)-{i}/10^7))'


MCOL = ['销额', '销票', '销笔', '购额', '购票', '购笔', '客收', '供付', '收入', '支出', '转入', '转出', '资金', '开额', '开税', '开张', '进额', '进税', '进张', '费额', '应收', '应付', '未开', '未收']


def months(bk):
    ws = bk.hidden('_月', '十二个月的合计（第 5 行是今年以前的累计）'); X = {n: CL(i) for i, n in enumerate(MCOL, 2)}; head(ws, 'A4', '年月')
    for q, c in X.items():
        head(ws, f'{c}4', q); bk.name(f'月_{q}', f'_月!${c}$6:${c}$17')
    for m in range(0, 13):
        r = 5 + m; ws[f'A{r}'].value = f'=年度*100+{m}' if m else '=年度*100'; cd = (lambda p: f'{p}_ym,$A{r}') if m else (lambda p: f'{p}_ym,">0",{p}_ym,"<"&$A{r}'); S = lambda p, c, *w: f'SUMIFS({p}_{c},{cd(p)}{"".join("," + x for x in w)})'; up = r - 1; v = {q: f'${c}{r}' for q, c in X.items()}
        net = lambda who, a, b: f'{S("资", a, f"资_{who}", chr(34) + ">0" + chr(34))}-{S("资", b, f"资_{who}", chr(34) + ">0" + chr(34))}'; run = lambda q, op, d: f'{X[q]}{up}+{d}' if m else f'{op}+{d}'
        eom = f'DATE(年度,{m}+1,0)'; F = {'销额': S('销', '额'), '销票': S('销', '票'), '销笔': f'COUNTIFS({cd("销")})', '购额': S('购', '额'), '购票': S('购', '票'), '购笔': f'COUNTIFS({cd("购")})', '客收': net('客', '收', '支'), '供付': net('供', '支', '收'),
             '收入': S('资', '收', '资_性,"<>3"'), '支出': S('资', '支', '资_性,"<>3"'), '转入': S('资', '收', '资_性,3'), '转出': S('资', '支', '资_性,3'), '资金': f'SUMIFS(账户期初,账户启用,"<="&{eom})+SUMIFS(资_收,资_日,">0",资_日,"<="&{eom})-SUMIFS(资_支,资_日,">0",资_日,"<="&{eom})',
             '开额': f'{S("开", "额")}+{S("税", "额", "税_向,1")}', '开税': f'{S("开", "税")}+{S("税", "税", "税_向,1")}', '开张': f'{S("开", "张")}+{S("税", "张", "税_向,1")}', '进额': f'{S("收", "额", '收_dx,">0"')}+{S("税", "额", "税_向,2", '税_dx,">0"')}', '费额': f'{S("收", "额", "收_dx,0")}+{S("税", "额", "税_向,2", "税_dx,0")}', '进税': f'{S("收", "税")}+{S("税", "税", "税_向,2")}', '进张': f'{S("收", "张")}+{S("税", "张", "税_向,2")}',
             '应收': run('应收', 'SUM(客_期初)', f'{v["销额"]}-{v["客收"]}'), '应付': run('应付', 'SUM(供_期初)', f'{v["购额"]}-{v["供付"]}'), '未开': run('未开', 'SUM(客_期票)', f'{v["销票"]}-{v["开额"]}'), '未收': run('未收', 'SUM(供_期票)', f'{v["购票"]}-{v["进额"]}')}
        for q, c in X.items():
            ws[f'{c}{r}'].value = f'=ROUND({F[q]},2)'


def build_raw(bk, caps=None):
    cap = {**CAP, **(caps or {})}
    for sh in (KH, GY):
        mirror(bk, sh, [('名', '简称', 't', '键'), ('票名', '开票名称', 't', '票名'), ('人', '联系人', 't', '人'), ('话', '电话', 't', '话'), ('账期', '账期', 't', '账期'), ('期初', '期初', 'n', '期初'), ('期票', '期初未开（收）', 'n', '期票')], cap[sh])
    mirror(bk, XS, goods(XS, '销', '对客', '对客起', '对客止'), cap[XS]); mirror(bk, CG, goods(CG, '购', '对供', '对供起', '对供止'), cap[CG])
    line = lambda who, dx, lo, hi: (lambda v, r: f'IF(AND({v[who]}={dx},{v["有"]}>={lo},{v["有"]}<={hi}),{v["有"]}*10^5+ROW()-4,0)')
    mirror(bk, ZJ, [('户', '账户序', 'i', 'zx'), ('类', '类别序', 'i', 'lx'), ('性', '属性', 'n', 'sx'), ('摘', '摘要', 't', '摘要'), ('收', '收入', 'n', '收'), ('支', '支出', 'n', '支'), ('客', '客户序', 'i', 'kx'), ('供', '供应商序', 'i', 'gx'), ('他', '其他往来序', 'i', 'tx'), ('对户', '对方账户序', 'n', 'dz'),
                    ('部', '项目/部门', 't', '部门'), ('备', '备注', 't', '备'), YM, ('明', '账户明细', 'f', line('户', '明户', '明起', '明止')), ('对客', '客户对账单', 'f', line('客', '对客', '对客起', '对客止')), ('对供', '供应商对账单', 'f', line('供', '对供', '对供起', '对供止'))], cap[ZJ])
    one = ('张', '张数', 'f', lambda v, r: f'IF({v["有"]}=0,0,1)')
    for sh in (XP, JP):
        mirror(bk, sh, [('dx', '单位序', 'i', 'dx'), ('额', '价税合计', 'n', '额'), ('税', '税额', 'n', '税'), one, YM], cap[sh])
    mirror(bk, SJ, [('向', '1 销项 2 进项', 'n', 'vx'), ('dx', '单位序', 'i', 'dx'), ('额', '价税合计', 'n', '额'), ('税', '税额', 'n', '税'), ('张', '张数', 'n', '张'), YM], cap[SJ])
    bases(bk); parties(bk, '_应收', KH, XS, 1, cap[KH]); parties(bk, '_应付', GY, CG, 2, cap[GY]); ranks(bk, cap); months(bk)
