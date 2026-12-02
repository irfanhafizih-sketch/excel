"""A097 report book, the hidden sheets: mirrors of the two entry books (资金镜像、合同镜像), one long 对方流水 (every 对方 side of every
source in one key space: 资金台帐, 成本登记, 往来调整, 期初往来, 期初余额), 列表 (settings, selections, companies), 账户底稿, 合同底稿,
项目底稿, 往来底稿 (unit × company), 税费底稿 (company × month from 开账), 月度底稿 (company × line × month of the chosen year).
All sums are SUMIFS over numeric keys of local ranges (LibreOffice and Excel are quick with those; ranges of another book are
copied every time a formula reads them, so the mirrors read every cell once)."""
from base97 import *

B = 3
SEG = {}          # segment name -> (first row, last row) of 对方流水


def rk(name):
    return nm(name, NAMES[name][1], B) if name in NAMES else name


# ===================================================================== mirrors
def build_mf(ws, ctx):
    """资金镜像: one row per 资金台帐 row: 净额、账户键、现金流量键、收入键、月序, and 单位键 (往来／应付 rows without the company)"""
    ws.sheet_properties.tabColor = TAB_GRAY
    X = lambda k, i: ctx.e(FJ, FJh[k], FJ0 + i - 1)

    def row(i, rr, c):
        return {'amt': f'=N({X("amt", i)})', 'ka': f'=N({X("ka", i)})', 'kf': f'=N({X("kf", i)})', 'kr': f'=N({X("kr", i)})',
                'mo': f'=N({X("mo", i)})', 'kc': f'=N({X("kc", i)})',
                'ku': (f'=IF(OR(INT({c("kc")}/{K_KIND * KM})={KIND_WL},INT({c("kc")}/{K_KIND * KM})={KIND_AP}),'
                       f'(INT({c("kc")}/{K_KIND * KM})*1000+MOD(INT({c("kc")}/{KM}),1000))*{KM}+MOD({c("kc")},{KM}),0)')}
    table(ws, '镜资', ['amt', 'ka', 'kf', 'kr', 'mo', 'kc', 'ku'], N_FJ, row, B, title_text='资金镜像（资金台帐每一行的净额和键）')


def build_ms(ws, ctx):
    """对方流水: key (A) and 借方 amount (B) of the 对方 side of every source; project cost stack in C/D"""
    ws.sheet_properties.tabColor = TAB_GRAY
    ws.cell(1, 1, '对方流水（资金台帐、成本登记、往来调整、期初往来、期初余额的对方：键、借方金额；项目成本：键、金额）').font = F_SECTION
    for c_, h in (('A', '对方键'), ('B', '借方'), ('C', '项目成本键'), ('D', '项目成本')):
        head(ws, D0 - 1, c_, h, helper=True)
    r = D0
    segs = [('资金', N_FJ), ('成本借', N_CB), ('成本贷', N_CB), ('调整借', N_TZ), ('调整贷', N_TZ), ('期初应付', N_QW),
            ('期初往来', N_QW), ('期初余额', N_QY)]
    mf0 = D0
    ent = [QY_ENT[t][0] for t in QY_ITEMS]
    sg = [QY_ENT[t][1] for t in QY_ITEMS]
    for name, n in segs:
        SEG[name] = (r, r + n - 1)
        for i in range(n):
            rr = r + i
            if name == '资金':
                a = f'=N({ctx.e(FJ, FJh["kc"], FJ0 + i)})'
                b = f"=-'{MF}'!$A${mf0 + i}"
                cc = f'=N({ctx.e(FJ, FJh["kp"], FJ0 + i)})'
                d = b
            elif name in ('成本借', '成本贷'):
                key = CBc['kd'] if name == '成本借' else CBc['kcr']
                a = f'=N({ctx.e(CB, key, CB0 + i)})'
                amt = f'N({ctx.e(CB, CBc["amt"], CB0 + i)})'
                b = f'=IF(A{rr}=0,0,{"" if name == "成本借" else "-"}{amt})'
                cc = f'=N({ctx.e(CB, CBc["kp"], CB0 + i)})' if name == '成本借' else None
                d = f'=IF(C{rr}=0,0,{amt})' if name == '成本借' else None
            elif name in ('调整借', '调整贷'):
                key = TZc['kd'] if name == '调整借' else TZc['kcr']
                a = f'=N({ctx.e(TZ, key, TZ0 + i)})'
                amt = f'N({ctx.e(TZ, TZc["amt"], TZ0 + i)})'
                b = f'=IF(A{rr}=0,0,{"" if name == "调整借" else "-"}{amt})'
                cc = f'=N({ctx.e(TZ, TZc["kp"], TZ0 + i)})' if name == '调整借' else None
                d = f'=IF(C{rr}=0,0,{amt})' if name == '调整借' else None
            elif name in ('期初应付', '期初往来'):
                ok = f'N({ctx.e(QW, QWc["ok"], QW0 + i)})'
                ci = f'N({ctx.e(QW, QWc["ci"], QW0 + i)})'
                ui = f'N({ctx.e(QW, QWc["ui"], QW0 + i)})'
                kind = KIND_AP if name == '期初应付' else KIND_WL
                a = f'=IF({ok}=1,({kind}*{K_KIND}+{ci}*1000+{ui})*{KM},0)'
                if name == '期初应付':
                    b = f'=IF(A{rr}=0,0,-N({ctx.e(QW, QWc["ap"], QW0 + i)}))'
                else:
                    b = f'=IF(A{rr}=0,0,N({ctx.e(QW, QWc["ow"], QW0 + i)}))'
                cc = d = None
            else:
                ok = f'N({ctx.e(QY, QYc["ok"], QY0 + i)})'
                ci = f'N({ctx.e(QY, QYc["ci"], QY0 + i)})'
                ii = f'MAX(1,N({ctx.e(QY, QYc["ii"], QY0 + i)}))'
                a = f'=IF({ok}=1,({KIND_BS}*{K_KIND}+{ci}*1000+CHOOSE({ii},{",".join(map(str, ent))}))*{KM},0)'
                b = f'=IF(A{rr}=0,0,CHOOSE({ii},{",".join(map(str, sg))})*N({ctx.e(QY, QYc["amt"], QY0 + i)}))'
                cc = d = None
            helper(ws, rr, 'A', a, INTF)
            helper(ws, rr, 'B', b, MONEYF)
            if cc:
                helper(ws, rr, 'C', cc, INTF)
                helper(ws, rr, 'D', d, MONEYF)
        r += n
    last = r - 1
    head(ws, D0 - 1, 'E', '公司序', helper=True)
    a0 = SEG['期初应付'][0]
    for rr in range(a0, last + 1):
        helper(ws, rr, 'E', f'=MOD(INT(A{rr}/{KM * 1000}),100)', INTF)
    nm('流_期初借', loc(ws.title, 'B', a0, last), B)
    nm('流_期初公司', loc(ws.title, 'E', a0, last), B)
    nm('流_键', loc(ws.title, 'A', D0, last), B)
    nm('流_借', loc(ws.title, 'B', D0, last), B)
    nm('流_项目键', loc(ws.title, 'C', D0, last), B)
    nm('流_项目额', loc(ws.title, 'D', D0, last), B)
    for name in ('资金', '成本贷', '调整借', '调整贷'):
        a, b = SEG[name]
        nm(f'流键_{name}', loc(ws.title, 'A', a, b), B)
        nm(f'流借_{name}', loc(ws.title, 'B', a, b), B)
    widths(ws, {'A': 14, 'B': 14, 'C': 12, 'D': 14})


def build_mc(ws, ctx):
    """合同镜像: 产值确认、销项、进项、成本登记、往来调整 rows (keys and amounts), side by side"""
    ws.sheet_properties.tabColor = TAB_GRAY
    ws.cell(1, 1, '合同镜像（产值确认、销项发票、进项发票、成本登记、往来调整每一行的键和金额）').font = F_SECTION
    blocks = [
        ('镜产', CZ, CZ0, N_CZ, CZc, [('kv', 'kv'), ('rk', 'rk'), ('amt', 'amt')], 2),
        ('镜销', XX, XX0, N_XX, FPc, [('kt', 'kt'), ('kh', 'kh'), ('kpj', 'kpj'), ('rk', 'rk'), ('amt', 'amt'), ('tax', 'tax'),
                                       ('total', 'total'), ('use', 'use')], 0),
        ('镜进', JX, JX0, N_JX, FPc, [('kt', 'kt'), ('kpj', 'kpj'), ('amt', 'amt'), ('tax', 'tax'), ('ded', 'ded'), ('total', 'total'),
                                       ('use', 'use'), ('ci', 'ci'), ('ui', 'ui')], 1),
        ('镜本', CB, CB0, N_CB, CBc, [('kcr', 'kcr'), ('amt', 'amt')], 1),
        ('镜调', TZ, TZ0, N_TZ, TZc, [('kd', 'kd'), ('kcr', 'kcr'), ('rk', 'rk'), ('amt', 'amt')], 2),
    ]
    out = {}
    c0 = 1
    starts = {}
    for prefix, sheet, r0, n, cmap, cols, extra in blocks:
        starts[prefix] = c0
        c0 += len(cols) + extra + 1                  # extra columns added below, then one empty column
    for prefix, sheet, r0, n, cmap, cols, extra in blocks:
        c0 = starts[prefix]
        keys = [k for k, _ in cols]
        src = dict(cols)

        def row(i, rr, c, sheet=sheet, r0=r0, cmap=cmap, src=src, keys=keys):
            return {k: f'=N({ctx.e(sheet, cmap[src[k]], r0 + i - 1)})' for k in keys}
        C = table(ws, prefix, keys, n, row, B, c0=c0)
        out[prefix] = C
    # 产值: project-month and company-month keys (from the contract)
    C = out['镜产']
    for j, (k, src) in enumerate((('kpm', '合_pi'), ('kcm', '合_ci'))):
        col_ = CL(CI(C['amt']) + 1 + j)
        head(ws, D0 - 1, col_, k, helper=True)
        for i in range(N_CZ):
            rr = D0 + i
            kv = f'{C["kv"]}{rr}'
            ws[f'{col_}{rr}'] = f'=IF({kv}=0,0,INDEX({src},INT({kv}/{KM}))*{KM}+MOD({kv},{KM}))'
        nm(f'镜产_{k}', loc(ws.title, col_, D0, D0 + N_CZ - 1), B)
    # 进项 unit key (per supplier, all companies / one company)
    C = out['镜进']
    col_ = CL(CI(C['ui']) + 1)
    head(ws, D0 - 1, col_, 'ku', helper=True)
    for i in range(N_JX):
        rr = D0 + i
        ws[f'{col_}{rr}'] = f'=IF(AND({C["use"]}{rr}=1,{C["ui"]}{rr}>0),{C["ci"]}{rr}*1000+{C["ui"]}{rr},0)'
    nm('镜进_ku', loc(ws.title, col_, D0, D0 + N_JX - 1), B)
    # 成本登记 / 往来调整 unit keys without the company (应付账款, 往来余额 for 全部公司)
    for prefix, keys in (('镜本', ['kcr']), ('镜调', ['kd', 'kcr'])):
        C = out[prefix]
        for k in keys:
            col_ = CL(CI(C[list(C)[-1]]) + 1 + keys.index(k))
            head(ws, D0 - 1, col_, k + 'u', helper=True)
            n = N_CB if prefix == '镜本' else N_TZ
            for i in range(n):
                rr = D0 + i
                kk = f'{C[k]}{rr}'
                ws[f'{col_}{rr}'] = (f'=IF(OR(INT({kk}/{K_KIND * KM})={KIND_WL},INT({kk}/{K_KIND * KM})={KIND_AP}),'
                                     f'(INT({kk}/{K_KIND * KM})*1000+MOD(INT({kk}/{KM}),1000))*{KM}+MOD({kk},{KM}),0)')
            nm(f'{prefix}_{k}u', loc(ws.title, col_, D0, D0 + n - 1), B)


# ===================================================================== 列表: settings, selections, companies
SETTING_NAMES = {'basis': '默认口径3', 'taxmode': '税金口径文字', 'title': '帐套名称3', 'vr': '估_增值比例', 'vt': '估_增值税率',
                 'fj': '估_附加', 'fjh': '估_附加减', 'sl': '估_水利', 'slh': '估_水利比', 'yh': '估_印花', 'yhh': '估_印花减',
                 'lr': '估_利润率', 'sd': '估_所得税'}


def build_lb(ws, ctx):
    ws.sheet_properties.tabColor = TAB_GRAY
    ws.cell(1, 1, '列表（设置、首页的选择、公司、下拉清单）').font = F_SECTION
    S = lambda k: ctx.e(CS, SET_V, SETr[k])
    items = [('开账日3', f'=IF(ISNUMBER({S("open")}),INT({S("open")}),DATE(2026,1,1))', DATE),
             ('开账年3', '=YEAR(开账日3)', INTF)]
    for k, name in SETTING_NAMES.items():
        if k in ('basis', 'taxmode', 'title'):
            items.append((name, f'=IF({S(k)}="","",{S(k)}&"")', GEN))
        else:
            items.append((name, f'=N({S(k)})', '0.00%'))
    items += [
        ('税金口径3', '=IF(税金口径文字="估算",2,1)', INTF),
        ('末记月', '=MAX(镜资_mo)', INTF),
        ('选年', f"=IF(ISNUMBER('{HOME}'!$B$4),INT('{HOME}'!$B$4),IF(末记月>0,开账年3+INT((末记月-1)/12),开账年3))", INTF),
        ('选月', (f"=IF(ISNUMBER('{HOME}'!$D$4),MAX(1,MIN(12,INT('{HOME}'!$D$4))),IF(AND(末记月>0,开账年3+INT((末记月-1)/12)=选年),"
                  f"MOD(末记月-1,12)+1,12))"), INTF),
        ('月末序', '=MAX(0,(选年-开账年3)*12+选月)', INTF),
        ('年初序', '=MAX(0,(选年-开账年3)*12)', INTF),
        ('上月序', '=MAX(0,月末序-1)', INTF),
        ('月末日', '=DATE(选年,选月+1,0)', DATE),
        ('选公司', f"=IF(TRIM('{HOME}'!$F$4&\"\")=\"\",0,IFERROR(MATCH(TRIM('{HOME}'!$F$4&\"\"),列表公司,0),0))", INTF),
        ('选公司名', '=IF(选公司=0,"全部公司合计",INDEX(列表公司,选公司)&"")', GEN),
        ('选项目', f"=IF(TRIM('{XMM}'!$B$3&\"\")=\"\",0,IFERROR(MATCH(TRIM('{XMM}'!$B$3&\"\"),项_name,0),0))", INTF),
        ('选块', f'=IF(选公司=0,{N_CO + 1},选公司)', INTF),
    ]
    hidden_names(ws, items, 'A', 'B', B, row0=3)
    # companies
    r0 = 40
    head(ws, r0 - 1, 'A', '序', helper=True)
    hdr = ['简称', '全称', '纳税人', '税率', '附加税率', '印花税率', '印花减征', '所得税率']
    for j, h in enumerate(hdr):
        head(ws, r0 - 1, CL(2 + j), h, helper=True)
    E = lambda k, i: ctx.e(CS, COc[k], CO0 + i)
    for i in range(N_CO):
        r = r0 + i
        helper(ws, r, 'A', i + 1, INTF)
        helper(ws, r, 'B', f'=IF({E("short", i)}="","",{E("short", i)}&"")')
        helper(ws, r, 'C', f'=IF({E("full", i)}="","",{E("full", i)}&"")')
        helper(ws, r, 'D', f'=IF({E("payer", i)}="","一般纳税人",{E("payer", i)}&"")')
        helper(ws, r, 'E', f'=IF(ISNUMBER({E("rate", i)}),{E("rate", i)},0.13)', '0%')
        helper(ws, r, 'F', f'=IF(ISNUMBER({E("fj", i)}),{E("fj", i)},0.12)', '0%')
        helper(ws, r, 'G', f'=IF(ISNUMBER({E("yh", i)}),{E("yh", i)},0.0003)', '0.00%')
        helper(ws, r, 'H', f'=IF(ISNUMBER({E("yhh", i)}),{E("yhh", i)},1)', '0%')
        helper(ws, r, 'I', f'=IF(ISNUMBER({E("sd", i)}),{E("sd", i)},0.05)', '0%')
    for name, c_ in (('列表公司', 'B'), ('公_全称', 'C'), ('公_附加', 'F'), ('公_印花', 'G'), ('公_印花减', 'H'), ('公_所得税', 'I')):
        nm(name, loc(ws.title, c_, r0, r0 + N_CO - 1), B)
    helper(ws, r0 + N_CO + 1, 'A', 'n公司')
    helper(ws, r0 + N_CO + 1, 'B', f'=IFERROR(LOOKUP(2,1/(LEN(列表公司)>0),ROW(列表公司))-{r0 - 1},0)', INTF)
    nm('n3_公司', f"'{ws.title}'!$B${r0 + N_CO + 1}", B)
    nm('L3_公司', f"OFFSET('{ws.title}'!$B${r0},0,0,MAX(1,n3_公司),1)", B)
    widths(ws, {'A': 12, 'B': 14, 'C': 24})


# ===================================================================== 账户底稿
def build_zd(ws, ctx):
    ws.sheet_properties.tabColor = TAB_GRAY
    E = lambda k, i: ctx.e(FS, ACCc[k], ACC0 + i - 1)

    def rng(lo, hi, a):
        return f'SUMIFS(镜资_amt,镜资_ka,">="&{a}*{KM}+{lo},镜资_ka,"<="&{a}*{KM}+{hi})'

    def row(i, rr, c):
        a = i
        return {
            'name': (f'=IF({E("name", i)}="","",{E("name", i)}&"")' if i == 1 else
                     f'=IF({E("name", i)}="","",IF(COUNTIF(${c("name")[0]}${D0}:{c("name")[0]}{rr - 1},{E("name", i)}&"")>0,"",'
                     f'{E("name", i)}&""))'),
            'ci': f'=IF({c("name")}="",0,N({E("ci", i)}))', 'tc': f'=MAX(1,N({E("tc", i)}))',
            'open': f'=IF({c("name")}="",0,N({E("open", i)}))',
            'state': f'=IF({E("state", i)}="","",{E("state", i)}&"")',
            'y0': f'=IF({c("name")}="",0,{c("open")}+{rng(1, "年初序", a)})',
            'pm': f'=IF({c("name")}="",0,{c("open")}+{rng(1, "上月序", a)})',
            'me': f'=IF({c("name")}="",0,{c("open")}+{rng(1, "月末序", a)})',
            'min': f'=IF({c("name")}="",0,SUMIFS(镜资_amt,镜资_ka,{a}*{KM}+月末序,镜资_amt,">0"))',
            'mout': f'=IF({c("name")}="",0,-SUMIFS(镜资_amt,镜资_ka,{a}*{KM}+月末序,镜资_amt,"<0"))',
            'yin': f'=IF({c("name")}="",0,SUMIFS(镜资_amt,镜资_ka,">="&{a}*{KM}+年初序+1,镜资_ka,"<="&{a}*{KM}+月末序,镜资_amt,">0"))',
            'yout': f'=IF({c("name")}="",0,-SUMIFS(镜资_amt,镜资_ka,">="&{a}*{KM}+年初序+1,镜资_ka,"<="&{a}*{KM}+月末序,镜资_amt,"<0"))',
            'cash': f'=IF({c("tc")}<=4,1,0)',
            'show': f'=IF(AND({c("name")}<>"",OR(选公司=0,{c("ci")}=选公司)),1,0)',
            'cnt': f'={c("show")}' if i == 1 else f'={c("cnt").replace(str(rr), str(rr - 1))}+{c("show")}',
        }
    keys = ['name', 'ci', 'tc', 'open', 'state', 'y0', 'pm', 'me', 'min', 'mout', 'yin', 'yout', 'cash', 'show', 'cnt']
    table(ws, '账', keys, N_ACC, row, B, text_keys=('name', 'state'), title_text='账户底稿（每个账户：年初、上月末、月末余额，本月、本年收支）')


# ===================================================================== 合同底稿
def build_hd(ws, ctx):
    ws.sheet_properties.tabColor = TAB_GRAY
    E = lambda k, i: ctx.e(HT, HTc[k], HT0 + i - 1)

    def V(h, t):
        return f'SUMIFS(镜产_amt,镜产_kv,">="&{h}*{KM}+1,镜产_kv,"<="&{h}*{KM}+{t})'

    def I(h, t):
        return f'SUMIFS(镜销_total,镜销_kh,">="&{h}*{KM}+1,镜销_kh,"<="&{h}*{KM}+{t})'

    def Cr(c, h, ci, t):
        k2 = f'({KIND_AR}*{K_KIND}+{ci}*1000+{h})*{KM}'
        return f'-SUMIFS(流_借,流_键,">="&{k2},流_键,"<="&{k2}+{t})'

    def row(i, rr, c):
        h = i
        f = {}
        for k in ('no', 'pj', 'party', 'co', 'kind', 'state'):
            f[k] = f'=IF({E(k, i)}="","",{E(k, i)}&"")'
        for k in ('pi', 'ui', 'ci', 'ok', 'bc', 'amt', 'settle', 'qamt', 'ov', 'oi', 'orc', 'oc', 'rate'):
            f[k] = f'=N({E(k, i)})'
        f['qdue'] = f'=IF(ISNUMBER({E("qdue", i)}),{E("qdue", i)},"")'
        ok = c('ok')
        for t, tag in (('年初序', '0'), ('上月序', '1'), ('月末序', '2')):
            f['v' + tag] = f'=IF({ok}<>1,0,{c("ov")}+{V(h, t)})'
            f['i' + tag] = f'=IF({ok}<>1,0,{c("oi")}+{I(h, t)})'
            f['c' + tag] = f'=IF({ok}<>1,0,{c("orc")}{Cr(c, h, c("ci"), t)})'
            f['r' + tag] = f'=IF({ok}<>1,0,CHOOSE(MAX(1,{c("bc")}),{c("v" + tag)},{c("i" + tag)},{c("c" + tag)}))'
            f['ar' + tag] = f'={c("r" + tag)}-{c("c" + tag)}'
        f['ar_open'] = f'=IF({ok}<>1,0,CHOOSE(MAX(1,{c("bc")}),{c("ov")},{c("oi")},{c("orc")})-{c("orc")})'
        f['show'] = f'=IF(AND({ok}=1,OR(选公司=0,{c("ci")}=选公司)),1,0)'
        f['ps'] = f'=IF(AND({ok}=1,选项目>0,{c("pi")}=选项目),1,0)'
        f['pcnt'] = f'={c("ps")}' if i == 1 else f'=N({c("pcnt").replace(str(rr), str(rr - 1))})+{c("ps")}'
        return f
    keys = (['no', 'pj', 'party', 'co', 'kind', 'state', 'pi', 'ui', 'ci', 'ok', 'bc', 'amt', 'settle', 'qamt', 'qdue', 'ov', 'oi', 'orc',
             'oc', 'rate'] + [p + t for t in '012' for p in ('v', 'i', 'c', 'r', 'ar')] + ['ar_open', 'show', 'ps', 'pcnt', 'cnt'])

    def row2(i, rr, c):
        f = row(i, rr, c)
        f['cnt'] = f'={c("show")}' if i == 1 else f'=N({c("cnt").replace(str(rr), str(rr - 1))})+{c("show")}'
        return f
    table(ws, '合', keys, N_HT, row2, B, text_keys=('no', 'pj', 'party', 'co', 'kind', 'state'),
          fmts={'qdue': DATE}, title_text='合同底稿（每个合同：年初、上月末、月末的累计产值、开票、收款、收入、应收）')


# ===================================================================== 项目底稿
def build_xd(ws, ctx):
    ws.sheet_properties.tabColor = TAB_GRAY
    E = lambda k, i: ctx.e(PJ, PJc[k], PJ0 + i - 1)
    S = lambda col, p: f'SUMIFS({col},合_pi,{p},合_ok,1)'

    def cost(p, k, t):
        return f'SUMIFS(流_项目额,流_项目键,">="&({p}*100+{k})*{KM}+1,流_项目键,"<="&({p}*100+{k})*{KM}+{t})'

    def tax(rng_k, rng_v, p, t, extra=''):
        return f'SUMIFS({rng_v},{rng_k},">="&{p}*{KM}+1,{rng_k},"<="&{p}*{KM}+{t}{extra})'

    def row(i, rr, c):
        p = i
        f = {'name': f'=IF({E("name", i)}="","",{E("name", i)}&"")', 'ci': f'=N({E("ci", i)})',
             'mgr': f'=IF({E("mgr", i)}="","",{E("mgr", i)}&"")', 'state': f'=IF({E("state", i)}="","",{E("state", i)}&"")'}
        f['co'] = f'=IF({c("ci")}<1,"",INDEX(列表公司,{c("ci")})&"")'
        f['nh'] = f'=COUNTIFS(合_pi,{p},合_ok,1)'
        for k_, col in (('amt', '合_amt'), ('settle', '合_settle'), ('qamt', '合_qamt'), ('oc', '合_oc'), ('v2', '合_v2'),
                        ('i2', '合_i2'), ('c2', '合_c2'), ('r2', '合_r2'), ('r0', '合_r0'), ('ar2', '合_ar2'), ('v0', '合_v0'),
                        ('i0', '合_i0'), ('c0', '合_c0')):
            f[k_] = f'={S(col, p)}'
        for k in range(1, N_CC + 2):
            f[f'k{k}'] = f'={cost(p, k, "月末序")}'
            f[f'y{k}'] = f'={cost(p, k, "年初序")}'
        f['cost'] = '=' + '+'.join(c(f'k{k}') for k in range(1, N_CC + 2)) + f'+{c("oc")}'
        f['ycost'] = '=' + '+'.join(f'{c("k" + str(k))}-{c("y" + str(k))}' for k in range(1, N_CC + 2))
        f['yrev'] = f'={c("r2")}-{c("r0")}'
        f['gp'] = f'={c("r2")}-{c("cost")}'
        f['ygp'] = f'={c("yrev")}-{c("ycost")}'
        f['gpr'] = f'=IF({c("r2")}=0,"",{c("gp")}/{c("r2")})'
        v = c('v2')
        vat = f'{v}/(1+估_增值税率)*估_增值税率*估_增值比例'
        f['est'] = (f'=IF({v}=0,0,{vat}+{vat}*估_附加*估_附加减+{v}/(1+估_增值税率)*估_水利*估_水利比+{v}*估_印花*估_印花减'
                    f'+{v}/(1+估_增值税率)*估_利润率*估_所得税)')
        f['xtax'] = f'={tax("镜销_kpj", "镜销_tax", p, "月末序")}'
        f['xamt'] = f'={tax("镜销_kpj", "镜销_amt", p, "月末序")}'
        f['jtax'] = f'={tax("镜进_kpj", "镜进_tax", p, "月末序", ",镜进_ded,1")}'
        f['show'] = (f'=IF(AND({c("name")}<>"",OR(选公司=0,{c("ci")}=选公司),OR({c("nh")}>0,{c("cost")}<>0,{c("r2")}<>0,'
                     f'{c("c2")}<>0)),1,0)')
        f['cnt'] = f'={c("show")}' if i == 1 else f'=N({c("cnt").replace(str(rr), str(rr - 1))})+{c("show")}'
        return f
    keys = (['name', 'ci', 'mgr', 'state', 'co', 'nh', 'amt', 'settle', 'qamt', 'oc', 'v2', 'i2', 'c2', 'r2', 'r0', 'ar2', 'v0', 'i0',
             'c0'] + [f'k{k}' for k in range(1, N_CC + 2)] + [f'y{k}' for k in range(1, N_CC + 2)] +
            ['cost', 'ycost', 'yrev', 'gp', 'ygp', 'gpr', 'est', 'xtax', 'xamt', 'jtax', 'show', 'cnt'])
    table(ws, '项', keys, N_PJ, row, B, text_keys=('name', 'mgr', 'state', 'co'), fmts={'gpr': PCTF},
          title_text='项目底稿（每个项目：合同汇总、累计成本按分类、本年、毛利、预计税费、发票税额）')


# ===================================================================== 往来底稿 (unit × company)
WD_BLOCKS = [('ap2', KIND_AP, '月末序', -1), ('ap0', KIND_AP, '年初序', -1), ('wl2', KIND_WL, '月末序', 1), ('wl0', KIND_WL, '年初序', 1)]


def build_wd(ws, ctx):
    """per 往来单位 row: name, 对应公司, then 16 company columns for each of: 应付 (we owe) at 月末 / 年初, 其他往来 (他欠我们) at
    月末 / 年初; then the selected company's (or all) values and this year's flows for the 应付账款 / 往来余额 lists"""
    ws.sheet_properties.tabColor = TAB_GRAY
    ws.cell(1, 1, '往来底稿（每个往来单位 × 每家公司：应付、其他往来的月末和年初余额；选的公司的本年发生）').font = F_SECTION
    E = lambda k, i: ctx.e(UN, UNc[k], UN0 + i)
    cols = {'name': 'A', 'oi': 'B', 'type': 'C'}
    c0 = 4
    for b, (tag, kind, t, sgn) in enumerate(WD_BLOCKS):
        for j in range(N_CO):
            cols[f'{tag}_{j + 1}'] = CL(c0 + b * N_CO + j)
    nxt = c0 + len(WD_BLOCKS) * N_CO
    extra = ['ap2s', 'ap0s', 'wl2s', 'wl0s', 'apadd', 'appay', 'wlout', 'wlin', 'show_ap', 'cnt_ap', 'show_wl', 'cnt_wl']
    for j, k in enumerate(extra):
        cols[k] = CL(nxt + j)
    for k, c_ in cols.items():
        head(ws, D0 - 1, c_, k, helper=True)
    for i in range(N_UN):
        r = D0 + i
        u = i + 1
        helper(ws, r, cols['name'], f'=IF({E("name", i)}="","",{E("name", i)}&"")')
        helper(ws, r, cols['oi'], f'=MAX(0,N({E("oi", i)}))', INTF)
        helper(ws, r, cols['type'], f'=IF({E("type", i)}="","",{E("type", i)}&"")')
        for tag, kind, t, sgn in WD_BLOCKS:
            for j in range(1, N_CO + 1):
                k0 = f'(({kind}*{K_KIND}+{j}*1000+{u})*{KM})'
                f = f'=IF($A{r}="",0,{"-" if sgn < 0 else ""}SUMIFS(流_借,流_键,">="&{k0},流_键,"<="&{k0}+{t}))'
                ws[f'{cols[f"{tag}_{j}"]}{r}'] = f
        for tag in ('ap2', 'ap0', 'wl2', 'wl0'):
            a, b = cols[f'{tag}_1'], cols[f'{tag}_{N_CO}']
            ws[f'{cols[tag + "s"]}{r}'] = f'=IF(选公司=0,SUM({a}{r}:{b}{r}),INDEX({a}{r}:{b}{r},选公司))'

        def kr(kind):
            """key range (lo, hi) of this year for unit u: company-free key when all companies, else the company's key"""
            ku = f'(({kind}*1000+{u})*{KM})'
            kc = f'(({kind}*{K_KIND}+选公司*1000+{u})*{KM})'
            return ku, kc

        ku, kc = kr(KIND_AP)
        add_all = f'SUMIFS(镜本_amt,镜本_kcru,">="&{ku}+年初序+1,镜本_kcru,"<="&{ku}+月末序)'
        add_one = f'SUMIFS(镜本_amt,镜本_kcr,">="&{kc}+年初序+1,镜本_kcr,"<="&{kc}+月末序)'
        ws[f'{cols["apadd"]}{r}'] = f'=IF($A{r}="",0,IF(选公司=0,{add_all},{add_one}))'
        pay_all = f'SUMIFS(流借_资金,镜资_ku,">="&{ku}+年初序+1,镜资_ku,"<="&{ku}+月末序)'
        pay_one = f'SUMIFS(流借_资金,流键_资金,">="&{kc}+年初序+1,流键_资金,"<="&{kc}+月末序)'
        ws[f'{cols["appay"]}{r}'] = f'=IF($A{r}="",0,IF(选公司=0,{pay_all},{pay_one}))'
        ku, kc = kr(KIND_WL)
        out_all = f'SUMIFS(流借_资金,镜资_ku,">="&{ku}+年初序+1,镜资_ku,"<="&{ku}+月末序,流借_资金,">0")'
        out_one = f'SUMIFS(流借_资金,流键_资金,">="&{kc}+年初序+1,流键_资金,"<="&{kc}+月末序,流借_资金,">0")'
        in_all = f'-SUMIFS(流借_资金,镜资_ku,">="&{ku}+年初序+1,镜资_ku,"<="&{ku}+月末序,流借_资金,"<0")'
        in_one = f'-SUMIFS(流借_资金,流键_资金,">="&{kc}+年初序+1,流键_资金,"<="&{kc}+月末序,流借_资金,"<0")'
        ws[f'{cols["wlout"]}{r}'] = f'=IF($A{r}="",0,IF(选公司=0,{out_all},{out_one}))'
        ws[f'{cols["wlin"]}{r}'] = f'=IF($A{r}="",0,IF(选公司=0,{in_all},{in_one}))'
        ap_any = f'OR({cols["ap2s"]}{r}<>0,{cols["ap0s"]}{r}<>0,{cols["apadd"]}{r}<>0,{cols["appay"]}{r}<>0)'
        wl_any = f'OR({cols["wl2s"]}{r}<>0,{cols["wl0s"]}{r}<>0,{cols["wlout"]}{r}<>0,{cols["wlin"]}{r}<>0)'
        ws[f'{cols["show_ap"]}{r}'] = f'=IF(AND($A{r}<>"",{ap_any}),1,0)'
        ws[f'{cols["show_wl"]}{r}'] = f'=IF(AND($A{r}<>"",{wl_any}),1,0)'
        for s_, c_ in (('show_ap', 'cnt_ap'), ('show_wl', 'cnt_wl')):
            ws[f'{cols[c_]}{r}'] = f'={cols[s_]}{r}' if i == 0 else f'={cols[c_]}{r - 1}+{cols[s_]}{r}'
    for k, c_ in cols.items():
        nm(f'往_{k}', loc(ws.title, c_, D0, D0 + N_UN - 1), B)
    # per company aggregates (BS lines) at 月末 / 年初: rows below the matrix
    agg0 = D0 + N_UN + 3
    ws.cell(agg0 - 1, 1, '按公司汇总（资产负债表用）').font = F_SECTION
    lines = [('应付账款', 'ap', 'MAX0'), ('预付账款', 'ap', 'NEG'), ('其他应收', 'wl', 'EXT+'), ('其他应付', 'wl', 'EXT-'),
             ('内部往来应收', 'wl', 'GRP+'), ('内部往来应付', 'wl', 'GRP-'), ('内部转账未达', 'wl', 'SELF')]
    AGG = {}
    rr = agg0
    for t in ('2', '0'):
        for label, fam, how in lines:
            ws.cell(rr, 1, f'{label}{"月末" if t == "2" else "年初"}')
            for j in range(1, N_CO + 1):
                col_ = f'{fam}{t}_{j}'
                v = f'往_{col_}'
                o = '往_oi'
                if how == 'MAX0':
                    f = f'=SUMPRODUCT(({v}>0)*{v})'
                elif how == 'NEG':
                    f = f'=-SUMPRODUCT(({v}<0)*{v})'
                elif how == 'EXT+':
                    f = f'=SUMPRODUCT(({o}=0)*({v}>0)*{v})'
                elif how == 'EXT-':
                    f = f'=-SUMPRODUCT(({o}=0)*({v}<0)*{v})'
                elif how == 'GRP+':
                    f = f'=SUMPRODUCT(({o}>0)*({o}<>{j})*({v}>0)*{v})'
                elif how == 'GRP-':
                    f = f'=-SUMPRODUCT(({o}>0)*({o}<>{j})*({v}<0)*{v})'
                else:
                    f = f'=SUMPRODUCT(({o}={j})*{v})'
                helper(ws, rr, CL(1 + j), f, MONEYF)
            AGG[(label, t)] = rr
            rr += 1
    for (label, t), r in AGG.items():
        nm(f'往汇_{label}{t}', f"'{ws.title}'!$B${r}:${CL(1 + N_CO)}${r}", B)
    widths(ws, {'A': 18})


# ===================================================================== 税费底稿 (company × month from 开账)
def build_sd(ws, ctx):
    ws.sheet_properties.tabColor = TAB_GRAY
    keys = ['c', 'm', 'xamt', 'xtax', 'jamt', 'jtax', 'prev', 'base', 'vat', 'carry', 'fj', 'yh', 'est', 'p1', 'p2', 'p3']

    def row(i, rr, c):
        ci = (i - 1) // TAXM + 1
        m = (i - 1) % TAXM + 1
        key = f'{ci}*{KM}+{m}'
        k6 = lambda k: f'SUMIFS(流_借,流_键,(({KIND_TAX}*{K_KIND}+{ci}*1000+{k})*{KM}+{m}))'
        return {
            'c': ci, 'm': m,
            'xamt': f'=SUMIFS(镜销_amt,镜销_kt,{key})',
            'xtax': f'=SUMIFS(镜销_tax,镜销_kt,{key})',
            'jamt': f'=SUMIFS(镜进_amt,镜进_kt,{key})',
            'jtax': f'=SUMIFS(镜进_tax,镜进_kt,{key},镜进_ded,1)',
            'prev': '=0' if m == 1 else f'={c("carry").replace(str(rr), str(rr - 1))}',
            'base': f'={c("prev")}+{c("xtax")}-{c("jtax")}',
            'vat': f'=MAX(0,{c("base")})',
            'carry': f'=MIN(0,{c("base")})',
            'fj': f'=ROUND({c("vat")}*INDEX(公_附加,{ci}),2)',
            'yh': f'=ROUND(({c("xamt")}+{c("jamt")})*INDEX(公_印花,{ci})*INDEX(公_印花减,{ci}),2)',
            'est': f'={c("vat")}+{c("fj")}+{c("yh")}',
            'p1': '=' + k6(1), 'p2': '=' + k6(2), 'p3': '=' + k6(3),
        }
    table(ws, '税', keys, N_CO * TAXM, row, B, title_text='税费底稿（每家公司、开账起每个月：销项、进项、留抵、应交增值税、附加、印花、实缴）')


# ===================================================================== 月度底稿 (company blocks × lines × 年前 + 12 months)
YD_LINES = (['营业收入'] + [f'营业成本-{k}' for k in COST_CLASSES] + ['营业成本合计', '毛利', '税金及附加', '销售费用', '管理费用-职工薪酬',
            '管理费用-其他', '财务费用', '营业利润', '营业外收入', '营业外支出', '利润总额', '所得税费用', '净利润', '累计利润总额']
            + [f'现金-{x}' for x in CF_ITEMS] + ['现金净增加', '实缴增值税及附加', '实缴企业所得税', '实缴其他税费', '估算增值税', '估算附加',
            '估算印花', '估算税金合计', '估算所得税', '销项金额', '销项税额', '进项金额', '进项税额'])
YDL = {n: i for i, n in enumerate(YD_LINES)}
YD_H = len(YD_LINES) + 2           # rows per company block
YD_R0 = 8                          # first block's first line row
YD_SLOTS = 13                      # B = 年前, C..N = month 1..12; O = 本年


def yd_row(c, line):
    """row of `line` in company c's block (c = 1..16, 17 = 合计)"""
    return YD_R0 + (c - 1) * YD_H + YDL[line]


def build_yd(ws, ctx):
    ws.sheet_properties.tabColor = TAB_GRAY
    ws.cell(1, 1, '月度底稿（每家公司一块：利润表、现金流量、税费，年前＋选的年份 1～12 月）').font = F_SECTION
    head(ws, 3, 'A', '月序下限', helper=True)
    head(ws, 4, 'A', '月序上限', helper=True)
    head(ws, 5, 'A', '项目', helper=True)
    ws['B3'] = '=1'
    ws['B4'] = '=年初序'
    head(ws, 5, 'B', '年前', helper=True)
    for j in range(1, 13):
        col_ = CL(2 + j)
        ws[f'{col_}3'] = f'=年初序+{j}'
        ws[f'{col_}4'] = f'=年初序+{j}'
        head(ws, 5, col_, f'{j}月', helper=True)
    head(ws, 5, 'O', '本年', helper=True)
    for c in range(1, N_CO + 2):
        base = YD_R0 + (c - 1) * YD_H
        ws.cell(base - 1, 1, '合计' if c > N_CO else f'公司{c}').font = F_SECTION
        for line in YD_LINES:
            r = yd_row(c, line)
            ws.cell(r, 1, line)
            for s in range(YD_SLOTS):
                col_ = CL(2 + s)
                lo, hi = f'{col_}$3', f'{col_}$4'
                if c > N_CO:
                    f = '=' + '+'.join(f'{col_}{yd_row(k, line)}' for k in range(1, N_CO + 1))
                    if line == '累计利润总额':
                        f = '=' + '+'.join(f'{col_}{yd_row(k, line)}' for k in range(1, N_CO + 1))
                else:
                    f = '=' + yd_formula(c, line, col_, lo, hi, s)
                ws[f'{col_}{r}'] = f
                ws[f'{col_}{r}'].number_format = MONEYF
            ws[f'O{r}'] = (f'=SUMIFS(C{r}:N{r},$C$4:$N$4,"<="&月末序)' if line != '累计利润总额' else f'=INDEX(C{r}:N{r},选月)')
            ws[f'O{r}'].number_format = MONEYF
    nm('月度_表', f"'{ws.title}'!$A${YD_R0}:$O${YD_R0 + (N_CO + 1) * YD_H}", B)
    widths(ws, {'A': 26})


def yd_formula(c, line, col_, lo, hi, s):
    """company c (1..16), month slot formula (lo..hi = 月序 range in row 3 / 4 of the column)"""
    def stack(kind, ent, sign=1):
        k0 = f'(({kind}*{K_KIND}+{c}*1000+{ent})*{KM})'
        f = f'SUMIFS(流_借,流_键,">="&{k0}+{lo},流_键,"<="&{k0}+{hi})'
        return f if sign > 0 else f'(-{f})'
    rk = f'{c}*{KM}'
    r = lambda ln: f'{col_}{yd_row(c, ln)}'
    if line == '营业收入':
        rng = lambda sumr, keyr: f'SUMIFS({sumr},{keyr},">="&{rk}+{lo},{keyr},"<="&{rk}+{hi})'
        return '+'.join([rng('镜产_amt', '镜产_rk'), rng('镜销_total', '镜销_rk'), rng('镜资_amt', '镜资_kr'), rng('镜调_amt', '镜调_rk')])
    if line.startswith('营业成本-'):
        k = COST_CLASSES.index(line.split('-', 1)[1]) + 1
        return stack(KIND_PL, k)
    if line == '营业成本合计':
        return '+'.join(r(f'营业成本-{k}') for k in COST_CLASSES)
    if line == '毛利':
        return f'{r("营业收入")}-{r("营业成本合计")}'
    if line == '税金及附加':
        return f'IF(税金口径3=2,{r("估算税金合计")},{r("实缴增值税及附加")}+{r("实缴其他税费")})'
    if line in ('销售费用', '管理费用-职工薪酬', '管理费用-其他', '财务费用', '营业外支出'):
        return stack(KIND_PL, PL_ITEM0 + PL_ITEMS.index(line) + 1)
    if line == '营业外收入':
        return stack(KIND_PL, PL_ITEM0 + PL_ITEMS.index(line) + 1, -1)
    if line == '营业利润':
        return (f'{r("毛利")}-{r("税金及附加")}-{r("销售费用")}-{r("管理费用-职工薪酬")}-{r("管理费用-其他")}'
                f'-{r("财务费用")}')
    if line == '利润总额':
        return f'{r("营业利润")}+{r("营业外收入")}-{r("营业外支出")}'
    if line == '所得税费用':
        return f'IF(税金口径3=2,{r("估算所得税")},{r("实缴企业所得税")})'
    if line == '净利润':
        return f'{r("利润总额")}-{r("所得税费用")}'
    if line == '累计利润总额':
        prev = f'{CL(1 + s)}{yd_row(c, line)}' if s > 0 else '0'
        return f'{prev}+{r("利润总额")}'
    if line.startswith('现金-'):
        k = CF_ITEMS.index(line.split('-', 1)[1]) + 1
        k0 = f'(({c}*100+{k})*{KM})'
        return f'SUMIFS(镜资_amt,镜资_kf,">="&{k0}+{lo},镜资_kf,"<="&{k0}+{hi})'
    if line == '现金净增加':
        return '+'.join(r(f'现金-{x}') for x in CF_ITEMS)
    if line in ('实缴增值税及附加', '实缴企业所得税', '实缴其他税费'):
        k = ['实缴增值税及附加', '实缴企业所得税', '实缴其他税费'].index(line) + 1
        return stack(KIND_TAX, k)
    sd = lambda col: f'SUMIFS(税_{col},税_c,{c},税_m,">="&{lo},税_m,"<="&{hi})'
    if line == '估算增值税':
        return sd('vat')
    if line == '估算附加':
        return sd('fj')
    if line == '估算印花':
        return sd('yh')
    if line == '估算税金合计':
        return f'{r("估算增值税")}+{r("估算附加")}+{r("估算印花")}'
    if line == '估算所得税':
        rate = f'INDEX(公_所得税,{c})'
        cum = r('累计利润总额')
        prev = f'{CL(1 + s)}{yd_row(c, "累计利润总额")}' if s > 0 else '0'
        # 利润总额 here is before 所得税, so no loop
        return f'ROUND({rate}*(MAX(0,{cum})-MAX(0,{prev})),2)'
    if line in ('销项金额', '销项税额', '进项金额', '进项税额'):
        col = {'销项金额': 'xamt', '销项税额': 'xtax', '进项金额': 'jamt', '进项税额': 'jtax'}[line]
        return sd(col)
    raise KeyError(line)


def build_ledgers(ws, ctx):
    build_mf(ws[MF], ctx)
    build_ms(ws[MS], ctx)
    build_mc(ws[MC], ctx)
    build_lb(ws[LB], ctx)
    build_zd(ws[ZD], ctx)
    build_hd(ws[HD], ctx)
    build_xd(ws[XD], ctx)
    build_wd(ws[WD], ctx)
    build_sd(ws[SD], ctx)
    build_yd(ws[YD], ctx)
    build_bd(ws[BD], ctx)


# ===================================================================== 资产负债底稿 (BS line × company, 月末 and 年初)
BD_LINES = ['货币资金', '应收票据及应收款项融资', '应收账款', '预付账款', '其他应收款', '内部往来（应收）', '内部转账未达', '固定资产',
            '其他资产', '资产合计', '短期借款', '长期借款', '应付票据', '应付账款', '预收账款', '其他应付款', '内部往来（应付）', '应交税费',
            '其他负债', '负债合计', '实收资本', '未分配利润', '所有者权益合计', '负债和所有者权益合计', '核对',
            '待查', '开账权益', '开账实收资本', '累计净利润', '累计利润总额', '估算累计', '实缴累计']
BDL = {n: D0 + i for i, n in enumerate(BD_LINES)}
BD_T = {'2': 2, '0': 2 + N_CO + 2}         # first company column of the 月末 / 年初 block


def bd_col(t, c):
    """column of company c (1..16, 17 = 合计) in block t ('2' 月末, '0' 年初)"""
    return CL(BD_T[t] + c - 1)


def build_bd(ws, ctx):
    ws.sheet_properties.tabColor = TAB_GRAY
    ws.cell(1, 1, '资产负债底稿（每家公司：月末、年初）').font = F_SECTION
    head(ws, D0 - 1, 'A', '项目', helper=True)
    for t, tag in (('2', '月末'), ('0', '年初')):
        for c in range(1, N_CO + 2):
            head(ws, D0 - 1, bd_col(t, c), f'{tag}{"合计" if c > N_CO else c}', helper=True)
    for line in BD_LINES:
        ws.cell(BDL[line], 1, line)
    for t in ('2', '0'):
        mo = '月末序' if t == '2' else '年初序'
        acc = '账_me' if t == '2' else '账_y0'
        ar = '合_ar2' if t == '2' else '合_ar0'
        for c in range(1, N_CO + 2):
            col_ = bd_col(t, c)
            R = lambda ln: f'{col_}{BDL[ln]}'
            if c > N_CO:
                for line in BD_LINES:
                    ws[f'{col_}{BDL[line]}'] = '=' + '+'.join(f'{bd_col(t, k)}{BDL[line]}' for k in range(1, N_CO + 1))
                    ws[f'{col_}{BDL[line]}'].number_format = MONEYF
                continue

            def st(kind, e):
                k0 = f'(({kind}*{K_KIND}+{c}*1000+{e})*{KM})'
                return f'SUMIFS(流_借,流_键,">="&{k0},流_键,"<="&{k0}+{mo})'
            W = lambda label: f'INDEX(往汇_{label}{t},{c})'
            ydr = lambda ln: yd_row(c, ln)
            cum = lambda ln: (f"('{YD}'!$B${ydr(ln)}+SUMIFS('{YD}'!$C${ydr(ln)}:$N${ydr(ln)},'{YD}'!$C$4:$N$4,\"<=\"&月末序))"
                              if t == '2' else f"'{YD}'!$B${ydr(ln)}")
            f = {
                '货币资金': f'SUMIFS({acc},账_ci,{c},账_tc,"<=3")+SUMIFS({acc},账_ci,{c},账_tc,4,{acc},">0")',
                '应收票据及应收款项融资': f'SUMIFS({acc},账_ci,{c},账_tc,">=5",{acc},">0")',
                '应收账款': f'SUMIFS({ar},合_ci,{c},{ar},">0")',
                '预付账款': W('预付账款'),
                '待查': '+'.join(st(KIND_BS, e) for e in (BS_DQ, BS_DQ_WL, BS_DQ_AP, BS_DQ_AR)),
                '其他应收款': f'{W("其他应收")}+MAX(0,{R("待查")})',
                '内部往来（应收）': W('内部往来应收'),
                '内部转账未达': f'{W("内部转账未达")}+{st(KIND_BS, BS_TRF)}',
                '固定资产': st(KIND_BS, BS_FA),
                '其他资产': st(KIND_BS, BS_OA),
                '资产合计': '+'.join(R(x) for x in ('货币资金', '应收票据及应收款项融资', '应收账款', '预付账款', '其他应收款',
                                                  '内部往来（应收）', '内部转账未达', '固定资产', '其他资产')),
                '短期借款': f'-{st(KIND_BS, BS_LOAN_S)}',
                '长期借款': f'-{st(KIND_BS, BS_LOAN_L)}',
                '应付票据': f'-SUMIFS({acc},账_ci,{c},账_tc,">=5",{acc},"<0")',
                '应付账款': W('应付账款'),
                '预收账款': f'-SUMIFS({ar},合_ci,{c},{ar},"<0")',
                '其他应付款': f'{W("其他应付")}+MAX(0,-{R("待查")})-SUMIFS({acc},账_ci,{c},账_tc,4,{acc},"<0")',
                '内部往来（应付）': W('内部往来应付'),
                '估算累计': f'SUMIFS(税_est,税_c,{c},税_m,"<="&{mo})+{cum("估算所得税")}',
                '实缴累计': '+'.join(st(KIND_TAX, e) for e in (1, 2, 3)),
                '应交税费': f'-{st(KIND_BS, BS_TAXP)}+IF(税金口径3=2,{R("估算累计")}-{R("实缴累计")},0)',
                '其他负债': f'-{st(KIND_BS, BS_OL)}',
                '负债合计': '+'.join(R(x) for x in ('短期借款', '长期借款', '应付票据', '应付账款', '预收账款', '其他应付款',
                                                  '内部往来（应付）', '应交税费', '其他负债')),
                '实收资本': f'-{st(KIND_BS, BS_CAP)}',
                '开账权益': f'SUMIFS(账_open,账_ci,{c})+SUMIFS(合_ar_open,合_ci,{c})+SUMIFS(流_期初借,流_期初公司,{c})',
                '开账实收资本': f'-SUMIFS(流_借,流_键,(({KIND_BS}*{K_KIND}+{c}*1000+{BS_CAP})*{KM}))',
                '累计净利润': cum('净利润'),
                '累计利润总额': cum('利润总额'),
                '未分配利润': f'{R("开账权益")}+{R("累计净利润")}',
                '所有者权益合计': f'{R("实收资本")}+{R("未分配利润")}',
                '负债和所有者权益合计': f'{R("负债合计")}+{R("所有者权益合计")}',
                '核对': f'ROUND({R("资产合计")}-{R("负债和所有者权益合计")},2)',
            }
            for line in BD_LINES:
                ws[f'{col_}{BDL[line]}'] = '=' + f[line]
                ws[f'{col_}{BDL[line]}'].number_format = MONEYF
    for line in BD_LINES:
        r = BDL[line]
        nm(f'资负2_{line}'.replace('（', '_').replace('）', ''), f"'{ws.title}'!${bd_col('2', 1)}${r}:${bd_col('2', N_CO + 1)}${r}", B)
        nm(f'资负0_{line}'.replace('（', '_').replace('）', ''), f"'{ws.title}'!${bd_col('0', 1)}${r}:${bd_col('0', N_CO + 1)}${r}", B)
    widths(ws, {'A': 22})


def bdn(t, line):
    return f'资负{t}_{line}'.replace('（', '_').replace('）', '')
