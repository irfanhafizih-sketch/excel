"""报表本的底稿：隐藏的「取_…」逐格引用录入本，「_名单」每个客户、供应商一行，「_算」日期。报表都从这里算，不直接连录入本做汇总。
收付款怎么冲：写了单号、对得上的先冲那一单；其他的（没写单号、对不上）按出货（入库）日期从最早的开始冲，期初欠款最先。
订金写了单号而货还没出的，留着当预收，不拿去冲别的单。"""
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import FormulaRule
from lay_my import *
from sty import *

K8 = 10 ** 10                                              # 冲抵先后键＝序×10^10＋日期×10^5＋行号
NKH, NGY = N_KH + N_KH2, N_GY + N_GY2


class Book:
    def __init__(self, wb, ext):
        self.wb, self.ext = wb, ext

    def src(self, sheet, ref):
        return f"'[1]{sheet}'!{ref}" if self.ext else f'{sheet}!{ref}'

    def name(self, n, ref):
        assert n not in self.wb.defined_names, n
        self.wb.defined_names[n] = DefinedName(n, attr_text=ref)


class Mirror:
    """cols: (key, 表头, 来源栏, 公式函数, 't' 文字／'n' 数字)。名称＝前缀_key；her＝她原来报表用的名称"""
    def __init__(self, bk, sheet, pre, source, has, cap, line, cols, her=None):
        ws = self.ws = bk.wb.create_sheet(sheet)
        ws.sheet_state = 'hidden'
        self.L = {'a': 'A'}
        for i, c in enumerate(cols, 2):
            self.L[c[0]] = CL(i)
        end = BOUND + 4
        for a, v in dict(A1='算到第几行', A2='录入本已用', A3='取数上限', B1='=MIN($B$2,$B$3)', B2=f'=MAX(0,N({bk.src(LK, f"$B${line}")}))', B3=f'=COUNT($A$5:$A${end})', D2='录入本有几行', D3='这里取到几行',
                         E2=f'=N({bk.src(LK, f"$C${line}")})', E3=f'=SUM({pre}_a)', D1=f'取数表：逐格引用录入本【{source}】，不要在这里填东西。快满时：选最后一整行复制，往下粘贴几千行。').items():
            ws[a].value = v
        head(ws, 'A4', '有')
        for c in cols:
            head(ws, f'{self.L[c[0]]}4', c[1])
        for k, L_ in self.L.items():
            ref = f'{sheet}!${L_}$5:INDEX({sheet}!${L_}$5:${L_}${end},MAX(1,{sheet}!$B$1))'
            bk.name(f'{pre}_{k}', ref)
            for n in (her or {}).get(k, []):
                bk.name(n, ref)
        for r in range(5, 5 + cap):
            ws[f'A{r}'].value = f'=IF(ROW()-4>$B$2,0,{bk.src(source, has + str(r))})'
            v = {k: f'${L_}{r}' for k, L_ in self.L.items()}
            for key, _, sc, fn, typ in cols:
                if sc:
                    s = bk.src(source, f'{sc}{r}')
                    f = f'=IF($A{r}=0,"",TRIM({s}&""))' if typ == 't' else f'=IF($A{r}=0,0,N({s}))'
                else:
                    f = '=' + fn(v, r)
                ws[f'{self.L[key]}{r}'].value = f


def party_lines(p, q, side, n):
    """销售、入库共用：谁、哪一单、收（付）了多少、还剩多少。p＝前缀、q＝名单前缀、side 1 应收 2 应付"""
    o = lambda k: f'{p}_{k}'
    dk = '流_dk' if side == 1 else '流_dg'
    amt = '流_ar' if side == 1 else '流_ap'
    key = 'dd' if side == 1 else 'sh'
    cols = [
        ('d0', '登记序', None, lambda v, r: f'IF({v["kh"]}="",0,IFERROR(MATCH({v["kh"]},{q}_登记,0),0))', 'n'),
        ('nw', '新名字', None, lambda v, r: f'IF(OR({v["kh"]}="",{v["d0"]}>0),0,IF(MATCH({v["kh"]},{o("kh")},0)=ROW()-4,1,0))', 'n'),
        ('nl', '新名字累计', None, None, 'n'),
        ('hs', '序', None, lambda v, r: f'IF({v["kh"]}="",0,IF({v["d0"]}>0,{v["d0"]},{n}+IFERROR(MATCH({v["kh"]},{q}_新名,0),-{n})))', 'n'),
        ('gk', '单键', None, lambda v, r: f'IF(OR({v["hs"]}=0,{v[key]}=""),"",{v["hs"]}&"|"&{v[key]})', 't')]
    if side == 1:
        cols.append(('sk', '送货单键', None, lambda v, r: f'IF(OR({v["hs"]}=0,{v["sh"]}=""),"",{v["hs"]}&"|"&{v["sh"]})', 't'))
    cols += [
        ('g', '第一行', None, lambda v, r: f'IF({v["gk"]}="",0,MATCH({v["gk"]},{o("gk")},0))', 'n'),
        ('wc', '还没出货/回货', None, lambda v, r: f'IF(AND({v["a"]}=1,OR({v["rq"]}<=0,{v["rq"]}>截止日)),1,0)', 'n'),
        ('ok', '计入', None, lambda v, r: f'IF(AND({v["hs"]}>0,{v["rq"]}>=启用日,{v["rq"]}<=截止日),{v["am"]},0)', 'n'),
        ('ps', '正数', None, lambda v, r: f'MAX(0,{v["ok"]})', 'n'),
        ('gd', '这一单收付', None, lambda v, r: f'IF({v["g"]}=0,0,SUMIF({dk},{v["g"]},{amt}))', 'n'),
        ('r1', '冲单后', None, lambda v, r: f'IF({v["ps"]}=0,0,IF({v["gd"]}<=0,{v["ps"]},ROUND(MAX(0,MIN({v["ps"]},SUMIFS({o("ps")},{o("g")},{v["g"]},{o("hh")},"<="&{v["hh"]})-{v["gd"]})),2)))', 'n'),
        ('hh', '行', None, lambda v, r: f'IF({v["a"]}=1,ROW()-4,0)', 'n'),
        ('ho', '留作预收付', None, lambda v, r: f'IF(OR({v["gd"]}<=0,{v["g"]}<>{v["hh"]}),0,IF(COUNTIFS({o("g")},{v["g"]},{o("wc")},1)=0,0,ROUND(MAX(0,{v["gd"]}-SUMIF({o("g")},{v["g"]},{o("ps")})),2)))', 'n'),
        ('kx', '先后', None, lambda v, r: f'IF({v["r1"]}=0,0,{v["hs"]}*10^10+{v["rq"]}*10^5+{v["hh"]})', 'n'),
        ('cu', '累计', None, lambda v, r: f'IF({v["r1"]}=0,0,SUMIF({o("kx")},"<="&{v["kx"]},{o("r1")})-INDEX({q}_前,{v["hs"]}))', 'n'),
        ('rm', '还没收付', None, lambda v, r: f'IF({v["r1"]}=0,0,ROUND(MAX(0,MIN({v["r1"]},INDEX({q}_期正,{v["hs"]})+{v["cu"]}-INDEX({q}_可冲,{v["hs"]}))),2))', 'n'),
        ('zk', '账龄键', None, lambda v, r: f'IF({v["rm"]}=0,0,{v["hs"]}*10+IF(截止日-{v["rq"]}<=30,1,IF(截止日-{v["rq"]}<=60,2,IF(截止日-{v["rq"]}<=90,3,4))))', 'n'),
        ('mk', '本年月份', None, lambda v, r: f'IF(AND({v["ok"]}<>0,{v["rq"]}>=年初),MONTH({v["rq"]}),0)', 'n'),
        ('dz', '对账键', None, lambda v, r: f'IF(AND({v["hs"]}>0,{v["hs"]}=对_{"客" if side == 1 else "供"}序,{v["rq"]}>=启用日,{v["rq"]}<=对_止),{v["rq"]}*10^7+10^6+{v["hh"]},0)', 'n'),
    ]
    if side == 1:
        cols.append(('dt', '单头', None, lambda v, r: f'IF(AND({v["g"]}>0,{v["g"]}={v["hh"]}),1,0)', 'n'))
        cols.append(('qf', '清单', None, lambda v, r: f'IF({v["hs"]}=0,0,IF(AND(OR(收单_名="",ISNUMBER(SEARCH(收单_名,{v["kh"]}))),OR(AND(收单_范=1,{v["rm"]}>0),AND(收单_范=2,{v["ok"]}<>0),AND(收单_范=3,{v["ok"]}<>0,{v["rq"]}>=月初),'
                                                     f'AND(收单_范=4,{v["wc"]}=1),AND(收单_范=5,{v["rm"]}>0,截止日-{v["rq"]}>提醒天数))),1,0))', 'n'))
    else:                                                       # 应付明细一张送货单一行
        cols += [('gh', '单头', None, lambda v, r: f'IF({v["hs"]}=0,0,IF(OR({v["g"]}=0,{v["g"]}={v["hh"]}),1,0))', 'n'),
                 ('gr', '整单没付', None, lambda v, r: f'IF({v["gh"]}=0,0,IF({v["g"]}=0,{v["rm"]},ROUND(SUMIF({o("g")},{v["g"]},{o("rm")}),2)))', 'n'),
                 ('go', '整单应付', None, lambda v, r: f'IF({v["gh"]}=0,0,IF({v["g"]}=0,{v["ok"]},ROUND(SUMIF({o("g")},{v["g"]},{o("ok")}),2)))', 'n'),
                 ('gw', '整单没回', None, lambda v, r: f'IF({v["gh"]}=0,0,IF({v["g"]}=0,{v["wc"]},COUNTIFS({o("g")},{v["g"]},{o("wc")},1)))', 'n'),
                 ('qf', '清单', None, lambda v, r: f'IF({v["gh"]}=0,0,IF(AND(OR(付单_名="",ISNUMBER(SEARCH(付单_名,{v["kh"]}))),OR(AND(付单_范=1,{v["gr"]}>0),AND(付单_范=2,{v["go"]}<>0),AND(付单_范=3,{v["go"]}<>0,{v["rq"]}>=月初),'
                                                          f'AND(付单_范=4,{v["gw"]}>0),AND(付单_范=5,{v["gr"]}>0,截止日-{v["rq"]}>提醒天数))),1,0))', 'n')]
    cols.append(('qn', '清单累计', None, None, 'n'))
    return cols


def running(cols):
    """累计栏：上一行＋这一行"""
    ix = {c[0]: CL(i) for i, c in enumerate(cols, 2)}
    out = []
    for c in cols:
        if c[0] in ('nl', 'qn', 'ml'):
            a, b = ix[c[0]], ix[{'nl': 'nw', 'qn': 'qf', 'ml': 'mw'}[c[0]]]
            c = (c[0], c[1], None, (lambda v, r, a=a, b=b: f'N(${a}{r - 1})+${b}{r}'), 'n')
        out.append(c)
    return out


def names_sheet(bk, sheet, q, side, n1, n2, typed):
    """每个客户／供应商一行：前 n1 行跟基础资料的行一样，后面 n2 行是没登记的"""
    ws = bk.wb.create_sheet(sheet); ws.sheet_state = 'hidden'
    N = n1 + n2
    p = '销' if side == 1 else '入'
    fk, am, dk = ('流_ks', '流_ar', '流_dk') if side == 1 else ('流_gs', '流_ap', '流_dg')
    ws['A1'].value = '每个' + ('客户' if side == 1 else '供应商') + '一行，自动算，不要填'
    ws['A2'].value, ws['B2'].value = '没登记的', f'=MAX({p}_nl)+MAX(流_{"nl" if side == 1 else "ml"})'
    ws['C2'].value, ws['D2'].value = '放不下的', f'=MAX(0,B2-{n2})'
    bk.name(f'{q}_放不下', f'{sheet}!$D$2')
    H = ['名称', '业务员', '期初', '收付合计', '出货入库合计', '月初前收付', '月初前出入库', '本年收付', '本年出入库', '已冲单', '留作预收付', '负数单', '可冲', '期正', '期初没清', '前', '没清', '余额', '预收付',
         '30天', '60天', '90天', '更久', '最近出入库', '最近收付', '显示', '排序', '名次', '年收付（报表用）', '年名次', '段收付', '段名次', '新名']
    K = ['名', '业', '期', '收', '出', '收0', '出0', '收年', '出年', '冲', '留', '负', '可冲', '期正', '期剩', '前', '没', '余', '预', 'a1', 'a2', 'a3', 'a4', '末出', '末收', '显', '排', '次', '流年', '年次', '流段', '段次', '新名0']
    C = {k: CL(i) for i, k in enumerate(K, 2)}
    ws['A4'].value = '序'
    for i, h in enumerate(H, 2):
        head(ws, (4, i), h)
    for k, L_ in C.items():
        if k != '新名0':
            bk.name(f'{q}_{k}', f'{sheet}!${L_}$5:${L_}${4 + N}')
    bk.name(f'{q}_登记', f'{sheet}!$B$5:$B${4 + n1}'); bk.name(f'{q}_新名', f'{sheet}!${C["新名0"]}$5:${C["新名0"]}${4 + n2}')
    nn = 'nl' if side == 1 else 'ml'
    fnm = '流_kh' if side == 1 else '流_gy'
    sg = ('流_sr', '流_zc') if side == 1 else ('流_zc', '流_sr')
    for r in range(5, 5 + N):
        i = r - 4
        c = {k: f'${L_}{r}' for k, L_ in C.items()}
        on = lambda f, z='0': f'=IF({c["名"]}="",{z},{f})'
        ws[f'A{r}'].value = i
        F = {}
        if i <= n1:
            F['名'] = f'=TRIM({bk.src(JC, typed["名"] + str(r))}&"")'
            F['业'] = f'={bk.src(JC, typed["业"] + str(r))}&""' if typed.get('业') else '=""'
            F['期'] = f'=IF({c["名"]}="",0,ROUND(N({bk.src(JC, typed["期"] + str(r))}),2))'
        else:
            F['名'] = f'={C["新名0"]}{r - n1}&""'
            F['业'] = on(f'IFERROR(INDEX(销_yw,MATCH({i},销_hs,0)),"")', '""') if side == 1 else '=""'
            F['期'] = '=0'
        if i <= n2:
            F['新名0'] = f'=IF({i}>$B$2,"",IF({i}<=MAX({p}_nl),INDEX({p}_kh,MATCH({i},{p}_nl,0)),INDEX({fnm},MATCH({i}-MAX({p}_nl),流_{nn},0))))'
        F['收'] = on(f'ROUND(SUMIF({fk},$A{r},{am}),2)'); F['出'] = on(f'ROUND(SUMIF({p}_hs,$A{r},{p}_ok),2)')
        F['收0'] = on(f'ROUND(SUMIFS({am},{fk},$A{r},流_rq,"<"&月初),2)'); F['出0'] = on(f'ROUND(SUMIFS({p}_ok,{p}_hs,$A{r},{p}_rq,"<"&月初),2)')
        F['收年'] = on(f'ROUND(SUMIFS({am},{fk},$A{r},流_rq,">="&年初),2)'); F['出年'] = on(f'ROUND(SUMIFS({p}_ok,{p}_hs,$A{r},{p}_rq,">="&年初),2)')
        F['冲'] = on(f'ROUND(SUMIF({p}_hs,$A{r},{p}_ps)-SUMIF({p}_hs,$A{r},{p}_r1),2)')
        F['留'] = on(f'ROUND(SUMIF({p}_hs,$A{r},{p}_ho)+MAX(0,SUMIFS({am},{fk},$A{r},{dk},-1)),2)')
        F['负'] = on(f'ROUND(MAX(0,-{c["期"]})-SUMIFS({p}_ok,{p}_hs,$A{r},{p}_ok,"<0"),2)')
        F['可冲'] = on(f'ROUND({c["收"]}-{c["冲"]}-{c["留"]}+{c["负"]},2)'); F['期正'] = f'=MAX(0,{c["期"]})'
        F['期剩'] = on(f'ROUND(MAX(0,MIN({c["期正"]},{c["期正"]}-{c["可冲"]})),2)')
        F['前'] = on(f'SUMIF({p}_kx,"<"&$A{r}*10^10,{p}_r1)')
        F['余'] = on(f'ROUND({c["期"]}+{c["出"]}-{c["收"]},2)')
        F['没'] = on(f'ROUND(MAX({c["余"]},{c["期剩"]}+SUMIF({p}_hs,$A{r},{p}_rm)),2)'); F['预'] = on(f'ROUND({c["没"]}-{c["余"]},2)')
        for j in range(1, 5):
            F[f'a{j}'] = on(f'SUMIF({p}_zk,$A{r}*10+{j},{p}_rm)')
        F['末出'] = on(f'_xlfn.MAXIFS({p}_rq,{p}_hs,$A{r},{p}_ok,"<>0")'); F['末收'] = on(f'_xlfn.MAXIFS(流_rq,{fk},$A{r},{am},"<>0")')
        F['显'] = on(f'IF(OR({c["期"]}<>0,{c["收"]}<>0,{c["出"]}<>0,{c["余"]}<>0),1,0)')
        F['排'] = f'=IF({c["显"]}=0,-9E+12,{c["余"]}-$A{r}/10^5)'; F['次'] = f'=IF({c["显"]}=0,0,RANK({c["排"]},${C["排"]}$5:${C["排"]}${4 + N}))'
        for a, b, lo, hi in (('流年', '年次', '管理年度*100', '管理年度*100+12'), ('流段', '段次', '段起', '段止')):
            f = '流_yf' if a == '流年' else '流_rq'
            F[a] = on(f'ROUND(SUMIFS({sg[0]},{fk},$A{r},{f},">="&{lo},{f},"<="&{hi},流水属性,"<>内部转账"),2)')
            F[b] = f'=IF({c[a]}=0,0,COUNTIF(${C[a]}$5:${C[a]}${4 + N},">"&{c[a]})+COUNTIF(${C[a]}$5:{c[a]},{c[a]}))'
        for k, f in F.items():
            ws[f'{C[k]}{r}'].value = f
    return ws


def build_core(bk, caps=None):
    caps = {**CAP, **(caps or {})}
    wb = bk.wb
    # ---------- 取_基础 ----------（A～I 跟录入本基础资料同一格，她原来的报表改名就能用）
    ws = wb.create_sheet('取_基础'); ws.sheet_state = 'hidden'
    ws['A1'].value = '取数表：账户、收支类别、入库类型、业务员、参数（逐格引用录入本【基础资料】）'
    for a, t in dict(B='账户', D='期初', E='启用', H='类别', I='属性', J='归到', K='支出累计', M='入库类型', N='业务员', P='参数').items():
        head(ws, f'{a}4', t)
    x = lambda col, r: bk.src(JC, f'{col}{r}')
    for r in range(5, 5 + N_ACC):
        ws[f'B{r}'].value = f'={x("B", r)}&""'; ws[f'D{r}'].value = f'=N({x("D", r)})'; ws[f'E{r}'].value = f'=N({x("E", r)})'
    for r in range(5, 5 + N_LB):
        ws[f'H{r}'].value = f'={x("H", r)}&""'; ws[f'I{r}'].value = f'={x("I", r)}&""'; ws[f'J{r}'].value = f'={x("J", r)}&""'
        ws[f'K{r}'].value = f'=N(K{r - 1})+IF(AND($H{r}<>"",$I{r}="支出"),1,0)'
    for r in range(5, 5 + N_LX):
        ws[f'M{r}'].value = f'={x("U", r)}&""'
    for r in range(5, 5 + 20):
        ws[f'N{r}'].value = f'={x("Y", r)}&""'
    ws['P5'].value = f'=N({x("AC", 5)})'; ws['P6'].value = f'={x("AC", 6)}&""'; ws['P7'].value = f'=N({x("AC", 7)})'
    for n, c, k in (('账户表', 'B', N_ACC), ('账户期初', 'D', N_ACC), ('账户启用', 'E', N_ACC), ('类别表', 'H', N_LB), ('类别属性', 'I', N_LB), ('类别归到', 'J', N_LB), ('类别支累', 'K', N_LB), ('入型表', 'M', N_LX), ('业务表', 'N', 20)):
        bk.name(n, f'取_基础!${c}$5:${c}${4 + k}')
    for n, c, k in (('选账户', 'B', N_ACC),):
        bk.name(n, f'取_基础!${c}$5:INDEX(取_基础!${c}$5:${c}${4 + k},MAX(1,COUNTIF(取_基础!${c}$5:${c}${4 + k},"?*")))')
    bk.name('启用日', '取_基础!$P$5'); bk.name('提醒天数', '取_基础!$P$7')
    # ---------- _算 ----------
    ws = wb.create_sheet('_算'); ws.sheet_state = 'hidden'
    ws['A1'].value = '日期：看哪一年哪一月（首页选，空着＝最近一次录的月份）'
    S = [('末录日', 'MAX(流_rq,销_rq,入_rq,启用日,43831)'), ('管理年度', 'IF(N(首页!$C$4)>=2000,首页!$C$4,YEAR(末录日))'), ('看月', 'IF(AND(N(首页!$C$5)>=1,N(首页!$C$5)<=12),首页!$C$5,IF(管理年度=YEAR(末录日),MONTH(末录日),12))'),
         ('月初', 'DATE(管理年度,看月,1)'), ('月末', 'DATE(管理年度,看月+1,0)'), ('年初', 'DATE(管理年度,1,1)'), ('截止日', 'IF(末录日>=月初,MIN(月末,末录日),月末)'),
         ('段起', 'N(任意时间段收支报表!$B$3)'), ('段止', 'N(任意时间段收支报表!$B$4)')]
    for i, (n, f) in enumerate(S, 3):
        ws[f'A{i}'].value, ws[f'B{i}'].value = n, '=' + f
        bk.name(n, f'_算!$B${i}')
    # ---------- 取_流水 ----------
    fl = [('rq', '日期', L['日期'], None, 'n'), ('zh', '账户', L['账户'], None, 't'), ('lb', '类别', L['类别'], None, 't'), ('zy', '摘要', L['摘要'], None, 't'), ('dh', '单号', L['单号'], None, 't'), ('sr', '收入', L['收入'], None, 'n'),
          ('zc', '支出', L['支出'], None, 'n'), ('kh', '客户', L['客户'], None, 't'), ('gy', '供应商', L['供应商'], None, 't'), ('qt', '其他单位', L['其他'], None, 't'), ('yw', '业务员', L['业务'], None, 't'), ('ss', '所属期', L['所属'], None, 'n'),
          ('df', '对方账户', L['对方'], None, 't'), ('bz', '备注', L['备注'], None, 't'), ('yf', '月份', L['月份'], None, 'n'), ('sx', '属性', L['属性'], None, 't'), ('wl', '归码', L['归码'], None, 'n'),
          ('hh', '行', None, lambda v, r: f'IF({v["a"]}=1,ROW()-4,0)', 'n'),
          ('zx', '账户序', None, lambda v, r: f'IF({v["a"]}=0,0,IFERROR(MATCH({v["zh"]},账户表,0),0))', 'n'), ('zm', '账户月', None, lambda v, r: f'{v["zx"]}*10^6+{v["yf"]}', 'n'), ('zn', '账户年', None, lambda v, r: f'{v["zx"]}*10^4+INT({v["yf"]}/100)', 'n'),
          ('k0', '客户登记序', None, lambda v, r: f'IF({v["kh"]}="",0,IFERROR(MATCH({v["kh"]},客_登记,0),0))', 'n'),
          ('nw', '新客户', None, lambda v, r: f'IF(OR({v["kh"]}="",{v["k0"]}>0),0,IF(ISNUMBER(MATCH({v["kh"]},销_kh,0)),0,IF(MATCH({v["kh"]},流_kh,0)=ROW()-4,1,0)))', 'n'), ('nl', '新客户累计', None, None, 'n'),
          ('ks', '客户序', None, lambda v, r: f'IF({v["kh"]}="",0,IF({v["k0"]}>0,{v["k0"]},{N_KH}+IFERROR(MATCH({v["kh"]},客_新名,0),-{N_KH})))', 'n'),
          ('g0', '供应商登记序', None, lambda v, r: f'IF({v["gy"]}="",0,IFERROR(MATCH({v["gy"]},供_登记,0),0))', 'n'),
          ('mw', '新供应商', None, lambda v, r: f'IF(OR({v["gy"]}="",{v["g0"]}>0),0,IF(ISNUMBER(MATCH({v["gy"]},入_kh,0)),0,IF(MATCH({v["gy"]},流_gy,0)=ROW()-4,1,0)))', 'n'), ('ml', '新供应商累计', None, None, 'n'),
          ('gs', '供应商序', None, lambda v, r: f'IF({v["gy"]}="",0,IF({v["g0"]}>0,{v["g0"]},{N_GY}+IFERROR(MATCH({v["gy"]},供_新名,0),-{N_GY})))', 'n'),
          ('ar', '收客户', None, lambda v, r: f'IF(AND(OR({v["wl"]}=1,{v["wl"]}=5),{v["ks"]}>0,{v["rq"]}>=启用日,{v["rq"]}<=截止日),ROUND({v["sr"]}-{v["zc"]},2),0)', 'n'),
          ('ap', '付供应商', None, lambda v, r: f'IF(AND({v["wl"]}=2,{v["gs"]}>0,{v["rq"]}>=启用日,{v["rq"]}<=截止日),ROUND({v["zc"]}-{v["sr"]},2),0)', 'n'),
          # 对上哪一单（第几行）；0＝没写单号，按先后冲；-1＝订金写了单号、单还没贴进来，先留着
          ('dk', '对上哪一单', None, lambda v, r: f'IF(OR({v["ar"]}=0,{v["dh"]}=""),0,IFERROR(MATCH({v["ks"]}&"|"&{v["dh"]},销_gk,0),IFERROR(INDEX(销_g,MATCH({v["ks"]}&"|"&{v["dh"]},销_sk,0)),IF({v["wl"]}=5,-1,0))))', 'n'),
          ('dg', '对上哪张送货单', None, lambda v, r: f'IF(OR({v["ap"]}=0,{v["dh"]}=""),0,IFERROR(MATCH({v["gs"]}&"|"&{v["dh"]},入_gk,0),0))', 'n'),
          ('mk', '本年月份', None, lambda v, r: f'IF(AND({v["rq"]}>=年初,{v["rq"]}<=截止日),MONTH({v["rq"]}),0)', 'n'),
          ('dz', '对账键', None, lambda v, r: f'IF(OR({v["a"]}=0,{v["rq"]}<启用日,{v["rq"]}>对_止),0,IF(OR(AND({v["ks"]}>0,{v["ks"]}=对_客序,OR({v["wl"]}=1,{v["wl"]}=5)),AND({v["gs"]}>0,{v["gs"]}=对_供序,{v["wl"]}=2)),{v["rq"]}*10^7+2*10^6+{v["hh"]},0))', 'n')]
    her = dict(rq=['流水日期'], zh=['流水账户'], lb=['流水类别'], sr=['流水收入'], zc=['流水支出'], kh=['流水客户'], gy=['流水供应商'], yf=['流水月份'], sx=['流水属性'])
    Mirror(bk, '取_流水', '流', LS, L['有'], caps[LS], 5, running(fl), her)
    # ---------- 取_销售、取_入库 ----------
    xs = [('rq', '出货日期', X['日'], None, 'n'), ('kh', '客户', X['客'], None, 't'), ('am', '应收金额', X['额'], None, 'n'), ('zj', '订单总金额', X['总'], None, 'n'), ('dd', '订单号', X['订单'], None, 't'), ('sh', '送货单号', X['送货'], None, 't'),
          ('yw', '业务员', X['业务'], None, 't'), ('sl', '数量', X['数量'], None, 'n'), ('bz', '备注', X['备注'], None, 't')]
    Mirror(bk, '取_销售', '销', XS, X['有'], caps[XS], 6, running(xs + party_lines('销', '客', 1, N_KH)))
    rk = [('rq', '回货日期', R['日期'], None, 'n'), ('kh', '供应商', R['供应商'], None, 't'), ('am', '应付金额', R['应付'], None, 'n'), ('lx', '类型', R['类型'], None, 't'), ('sh', '送货单号', R['送货'], None, 't'), ('dd', '生产单号', R['单号'], None, 't'),
          ('cz', '材质', R['材质'], None, 't'), ('gg', '规格', R['规格'], None, 't'), ('wk', '宽', R['宽'], None, 'n'), ('ch', '长', R['长'], None, 'n'), ('dw', '单位', R['单位'], None, 't'), ('sl', '回货数量', R['回'], None, 'n'), ('dj', '单价', R['单价'], None, 'n'),
          ('je', '算的金额', R['金额'], None, 'n'), ('bz', '备注', R['备注'], None, 't')]
    Mirror(bk, '取_入库', '入', RK, R['有'], caps[RK], 7, running(rk + party_lines('入', '供', 2, N_GY)))
    names_sheet(bk, '_客户', '客', 1, N_KH, N_KH2, dict(名='L', 业='M', 期='N'))
    names_sheet(bk, '_供应商', '供', 2, N_GY, N_GY2, dict(名='Q', 期='R'))
