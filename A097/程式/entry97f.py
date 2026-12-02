"""A097 book 1 — 资金台帐: 账户设置 (资金账户、收支类别), 资金台帐 (all accounts, all companies, one row per money movement, the
account's balance after the row), 清单 (hidden: lists from 工程合同 through [1], drop-down lists, message texts).
Per row only O(1) look-ups (MATCH into the short lists) and the running balance (the account's previous row, looked for in the
300 rows above first); the keys the report book sums are worked out here."""
from base97 import *
from presets97 import CATEGORIES, COST_CLASS_NOTES

B = 1
Y0 = '开账年'
OPEN = '开账日'


def F(k):
    return FJc[k] if k in FJc else FJh[k]


# ===================================================================== 账户设置
def build_fs(ws, ctx):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '资金台帐 · 账户设置（资金账户、收支类别）', CATc['tip'])
    note(ws, '① 资金账户：每个账户选所属公司（公司在【工程合同】的公司设置里登记），开账日余额＝开账那天账上的钱（开账日期也在【工程合同】的'
             '公司设置）。账户类型：银行存款、现金、其他货币资金（京东、支付宝余额）、个人卡（老板、员工的私人卡替公司收付）算资金；票据（承兑汇票、'
             '支票）、保理算应收票据（不算现金流量）。名称不能重复。② 收支类别＝资金台帐的「明细科目」：类型决定这笔钱的另一边记到哪里'
             '（见【台帐说明】），成本要选成本分类，利润表要选利润表项目，税费要选税种。可以往下加，名称别改（台帐里已经用的会对不上）。',
         CATc['tip'], height=70)
    ws.freeze_panes = 'A5'
    # ① accounts
    section(ws, 3, '① 资金账户（最多 %d 个）' % N_ACC, 1)
    for k, h in ACC_SPEC:
        head(ws, 4, ACCc[k], h, helper=k in ('ci', 'tc'))
    section(ws, 3, '② 收支类别（明细科目）', CIx(CATc['name']))
    for k, h in CAT_SPEC:
        head(ws, 4, CATc[k], h, helper=k in ('tc', 'lc', 'cfc'))
    ws.row_dimensions[4].height = 40
    widths(ws, {ACCc['name']: 16, ACCc['co']: 12, ACCc['type']: 11, ACCc['open']: 14, ACCc['bank']: 18, ACCc['state']: 7,
                ACCc['note']: 14, ACCc['ci']: 5, ACCc['tc']: 5, ACCc['tip']: 30, 'K': 2,
                CATc['name']: 15, CATc['type']: 10, CATc['line']: 16, CATc['cf']: 18, CATc['note']: 30, CATc['tc']: 5, CATc['lc']: 5,
                CATc['cfc']: 5, CATc['tip']: 26})
    A = ACCc
    an = f'${A["name"]}${ACC0}:${A["name"]}${ACC1}'
    for r in range(ACC0, ACC1 + 1):
        for k in ('name', 'co', 'type', 'open', 'bank', 'state', 'note'):
            inp(ws, r, A[k], None, MONEY0 if k == 'open' else None)
        c = lambda k: f'{A[k]}{r}'
        helper(ws, r, A['ci'], f'=IF({tr(c("co"))}="",0,IFERROR(MATCH({tr(c("co"))},清单公司,0),-1))', INTF)
        helper(ws, r, A['tc'], f'=IF({tr(c("type"))}="",0,IFERROR(MATCH({tr(c("type"))},清单账户类型,0),0))', INTF)
        chain = codechain(B, [
            (f'COUNTIF(${A["name"]}${ACC0}:{A["name"]}{r},{c("name")})>1', '账户名称重复（台帐只认上面那个）'),
            (wild(c('name')), WILD_MSG),
            (f'{c("ci")}=0', '没选所属公司（这个账户的流水不算）'),
            (f'{c("ci")}=-1', '所属公司不在【工程合同】的公司设置里'),
            (f'{c("tc")}=0', '注意：没选账户类型（按银行存款算）'),
            (f'AND({c("open")}<>"",NOT(ISNUMBER({c("open")})))', '开账日余额要填数字'),
        ])
        auto(ws, r, A['tip'], f'=IF({tr(c("name"))}="","",IF({chain}=0,"",INDEX(提示,{chain})&""))')
    tip_rules(ws, A['tip'], ACC0, ACC1)
    for k in ('ci', 'tc'):
        ws.column_dimensions[A[k]].hidden = True
    dv(ws, '=L_公司', f'{A["co"]}{ACC0}:{A["co"]}{ACC1}')
    dv(ws, ','.join(ACC_TYPES), f'{A["type"]}{ACC0}:{A["type"]}{ACC1}')
    dv(ws, '在用,已注销', f'{A["state"]}{ACC0}:{A["state"]}{ACC1}')
    nm('账户名称', loc(ws.title, A['name'], ACC0, ACC1), B)
    nm('账户公司序', loc(ws.title, A['ci'], ACC0, ACC1), B)
    nm('账户类型码', loc(ws.title, A['tc'], ACC0, ACC1), B)
    nm('账户期初', loc(ws.title, A['open'], ACC0, ACC1), B)
    # ② categories
    K = CATc
    for i in range(N_CAT):
        r = CAT0 + i
        for k in ('name', 'type', 'line', 'cf', 'note'):
            inp(ws, r, K[k])
        if i < len(CATEGORIES):
            n_, t_, l_, cf_, d_ = CATEGORIES[i]
            ws[f'{K["name"]}{r}'] = n_
            ws[f'{K["type"]}{r}'] = t_
            if l_:
                ws[f'{K["line"]}{r}'] = l_
            if cf_:
                ws[f'{K["cf"]}{r}'] = cf_
            if d_:
                ws[f'{K["note"]}{r}'] = d_
        c = lambda k: f'{K[k]}{r}'
        helper(ws, r, K['tc'], f'=IF({tr(c("type"))}="",0,IFERROR(MATCH({tr(c("type"))},清单类别类型,0),0))', INTF)
        lc = (f'IF({c("tc")}={T_COST},IFERROR(MATCH({tr(c("line"))},清单成本分类,0),0),IF({c("tc")}={T_PL},'
              f'IFERROR(MATCH({tr(c("line"))},清单利润表项目,0),0),IF({c("tc")}={T_TAX},IFERROR(MATCH({tr(c("line"))},清单税种,0),0),0)))')
        helper(ws, r, K['lc'], '=' + lc, INTF)
        helper(ws, r, K['cfc'], f'=IF({tr(c("cf"))}="",0,IFERROR(MATCH({tr(c("cf"))},清单现金流量,0),0))', INTF)
        chain = codechain(B, [
            (f'COUNTIF(${K["name"]}${CAT0}:{K["name"]}{r},{c("name")})>1', '类别名称重复（台帐只认上面那个）'),
            (wild(c('name')), WILD_MSG),
            (f'{c("tc")}=0', '没选类型（用这个类别的钱算待查）'),
            (f'AND({c("tc")}={T_COST},{c("lc")}=0)', '成本类别要选成本分类'),
            (f'AND({c("tc")}={T_PL},{c("lc")}=0)', '利润表类别要选利润表项目'),
            (f'AND({c("tc")}={T_TAX},{c("lc")}=0)', '税费类别要选税种'),
            (f'AND({tr(c("cf"))}<>"",{c("cfc")}=0)', '现金流量项目不在清单里（按类型算）'),
        ])
        auto(ws, r, K['tip'], f'=IF({tr(c("name"))}="","",IF({chain}=0,"",INDEX(提示,{chain})&""))')
    tip_rules(ws, K['tip'], CAT0, CAT1)
    for k in ('tc', 'lc', 'cfc'):
        ws.column_dimensions[K[k]].hidden = True
    dv(ws, ','.join(CAT_TYPES), f'{K["type"]}{CAT0}:{K["type"]}{CAT1}')
    dv(ws, '=L_项目码', f'{K["line"]}{CAT0}:{K["line"]}{CAT1}')
    dv(ws, '=L_现金流量', f'{K["cf"]}{CAT0}:{K["cf"]}{CAT1}')
    nm('类别名称', loc(ws.title, K['name'], CAT0, CAT1), B)
    nm('类别类型码', loc(ws.title, K['tc'], CAT0, CAT1), B)
    nm('类别项目码', loc(ws.title, K['lc'], CAT0, CAT1), B)
    nm('类别现金流码', loc(ws.title, K['cfc'], CAT0, CAT1), B)


# ===================================================================== 资金台帐
def fj_formulas(r):
    """the worked-out cells of 资金台帐 row r"""
    c = lambda k: f'{F(k)}{r}'
    blk = (r - FJ0) // BAL_B
    bs = FJ0 + blk * BAL_B
    if blk == 0:
        base = f'N(INDEX(账户期初,{c("ai")}))'
    else:
        cp = CL(CP_C0 + blk - 1)
        base = f"N(INDEX('{FL}'!${cp}${CP_R0}:${cp}${CP_R0 + N_ACC - 1},{c('ai')}))"
    W_, K_ = F('amt'), F('ak')
    bal_sum = f'SUMIFS(${W_}${bs}:{W_}{r},${K_}${bs}:{K_}{r},{c("ai")})'
    g, h = c('inc'), c('exp')
    lc = f'INDEX(类别项目码,MAX(1,{c("ki")}))'
    q = c('ci')
    S = c('ty')
    dq = f'{KIND_BS * K_KIND}+{q}*1000+{BS_DQ}'
    kcode = (f'IF({S}={T_REC},IF({c("hi")}>0,{KIND_AR * K_KIND}+{q}*1000+{c("hi")},{KIND_BS * K_KIND}+{q}*1000+{BS_DQ_AR}),'
             f'IF({S}={T_COST},IF({lc}>0,{KIND_PL * K_KIND}+{q}*1000+{lc},{dq}),'
             f'IF({S}={T_PAY},IF({c("ui")}>0,{KIND_AP * K_KIND}+{q}*1000+{c("ui")},{KIND_BS * K_KIND}+{q}*1000+{BS_DQ_AP}),'
             f'IF({S}={T_PL},IF({lc}>0,{KIND_PL * K_KIND}+{q}*1000+{PL_ITEM0}+{lc},{dq}),'
             f'IF({S}={T_WL},IF({c("ui")}>0,{KIND_WL * K_KIND}+{q}*1000+{c("ui")},{KIND_BS * K_KIND}+{q}*1000+{BS_DQ_WL}),'
             f'IF({S}={T_LOAN_S},{KIND_BS * K_KIND}+{q}*1000+{BS_LOAN_S},IF({S}={T_LOAN_L},{KIND_BS * K_KIND}+{q}*1000+{BS_LOAN_L},'
             f'IF({S}={T_CAP},{KIND_BS * K_KIND}+{q}*1000+{BS_CAP},IF({S}={T_TRF},{KIND_BS * K_KIND}+{q}*1000+{BS_TRF},'
             f'IF({S}={T_FA},{KIND_BS * K_KIND}+{q}*1000+{BS_FA},IF({S}={T_TAX},IF({lc}>0,{KIND_TAX * K_KIND}+{q}*1000+{lc},{dq}),'
             f'{KIND_BS * K_KIND}+{q}*1000+{BS_DQ})))))))))))')
    # 收工程款 / 付供应商款 / 往来 rows that cannot be placed go to 待查 too (the kcode above does that for missing 合同 / 单位);
    # a category that is missing or has no type (S=0) is 待查
    uc = f'IF({c("ui")}>0,INDEX(清单往来对应公司序,{c("ui")}),0)'
    w = c('amt')
    cfl_type = (f'IF({S}={T_REC},1,IF(OR({S}={T_COST},{S}={T_PAY}),3,IF({S}={T_PL},IF({w}>0,2,IF({lc}=1,4,6)),'
                f'IF({S}={T_WL},IF({uc}={q},16,IF({uc}>0,IF({w}>0,13,14),IF({w}>0,2,6))),'
                f'IF(OR({S}={T_LOAN_S},{S}={T_LOAN_L}),IF({w}>0,10,11),IF({S}={T_CAP},IF({w}>0,9,12),IF({S}={T_TRF},16,'
                f'IF({S}={T_FA},IF({w}>0,7,8),IF({S}={T_TAX},5,15)))))))))')
    cfo = f'INDEX(类别现金流码,MAX(1,{c("ki")}))'
    nolc = f'AND(OR({S}={T_COST},{S}={T_PL},{S}={T_TAX}),{lc}=0)'
    cfl = f'IF({nolc},15,IF(AND({c("ki")}>0,{S}<>{T_TRF},{cfo}>0,NOT(AND({S}={T_WL},{uc}={q}))),{cfo},{cfl_type}))'
    datev_ok = f'AND(ISNUMBER({c("date")}),{c("date")}>=36526,{c("date")}<73051)'
    has = f'OR({tr(g)}<>"",{tr(h)}<>"")'
    content = f'OR({tr(c("acc"))}<>"",{has},{tr(c("cat"))}<>"")'
    numok = f'AND(OR({tr(g)}="",ISNUMBER({g})),OR({tr(h)}="",ISNUMBER({h})))'
    chain = codechain(B, [
        (f'AND({tr(c("date"))}="",{content})', '没填日期（这一行不算）'),
        (f'AND({tr(c("date"))}<>"",NOT({datev_ok}))', '日期不对（这一行不算）'),
        (f'AND({c("mo")}=0,{datev_ok},{content})', '（开账以前的，不算）'),
        (f'AND({tr(c("acc"))}="",{has})', '没填账户（这一行不算）'),
        (f'{c("ai")}=-1', '账户不在【账户设置】（这一行不算）'),
        (f'AND({c("ai")}>0,{c("ci")}<1)', '这个账户在【账户设置】没选对所属公司（这一行不算）'),
        (f'NOT({numok})', '收入、支出要填数字（这一行不算）'),
        (f'AND({tr(c("acc"))}<>"",NOT({has}))', '没填收入或支出（这一行不算）'),
        (f'AND({c("ok")}=1,{c("ki")}=0)', '没填明细科目（钱照样算在账户上，分类算待查）'),
        (f'AND({c("ok")}=1,{c("ki")}=-1)', '明细科目不在【账户设置】的收支类别里（钱照样算，分类算待查）'),
        (f'AND({c("ok")}=1,{S}=0)', '这个明细科目在【账户设置】没选类型（钱照样算，分类算待查）'),
        (f'AND({c("ok")}=1,{nolc})', '这个明细科目在【账户设置】没选成本分类／利润表项目／税种（钱照样算，分类算待查）'),
        (f'AND({c("ok")}=1,{S}={T_REC},{c("pi")}=0)', '收工程款要填项目名称（分类算待查）'),
        (f'AND({c("ok")}=1,{S}={T_REC},{c("pi")}=-1)', '项目不在【工程合同】的项目档案里（分类算待查）'),
        (f'AND({c("ok")}=1,{S}={T_REC},{c("hi")}=0)', '这家公司在这个项目没有对上合同：对方名称填合同方，或者这家公司在这个项目只登记一个合同（分类算待查）'),
        (f'AND({c("ok")}=1,OR({S}={T_PAY},{S}={T_WL}),{c("ui")}=0)', '要填对方名称（往来单位）（分类算待查）'),
        (f'AND({c("ok")}=1,OR({S}={T_PAY},{S}={T_WL}),{c("ui")}=-1)', '对方名称不在【工程合同】的往来单位里（分类算待查）'),
        (f'AND({c("ok")}=1,OR({S}={T_COST},{S}={T_PL}),{c("pi")}=-1)', '注意：项目不在项目档案里（算公司共同成本／费用）'),
        (f'AND({c("ok")}=1,{tr(g)}<>"",{tr(h)}<>"",N({g})<>0,N({h})<>0)', '注意：收入、支出都填了（按收入－支出算）'),
        (f'AND({c("ok")}=1,N({c("bal")})<-0.005,INDEX(账户类型码,MAX(1,{c("ai")}))<>4)', '注意：这个账户的余额成负数了'),
    ])
    return {
        'ai': f'=IF({tr(c("acc"))}="",0,IFERROR(MATCH({tr(c("acc"))},账户名称,0),-1))',
        'ci': f'=IF({c("ai")}<1,0,N(INDEX(账户公司序,{c("ai")})))',
        'ki': f'=IF({tr(c("cat"))}="",0,IFERROR(MATCH({tr(c("cat"))},类别名称,0),-1))',
        'ty': f'=IF({c("ki")}<1,0,N(INDEX(类别类型码,{c("ki")})))',
        'pi': f'=IF({tr(c("pj"))}="",0,IFERROR(MATCH({tr(c("pj"))},清单项目,0),-1))',
        'ui': f'=IF({tr(c("party"))}="",0,IFERROR(MATCH({tr(c("party"))},清单往来,0),-1))',
        'hi': (f'=IF(OR({S}<>{T_REC},{c("pi")}<1,{q}<1),0,IFERROR(MATCH(({q}*1000+{c("pi")})*1000+MAX({c("ui")},0),清单合同键,0),'
               f'IFERROR(MATCH(({q}*1000+{c("pi")})*1000,清单合同兜底键,0),0)))'),
        'amt': f'=N({g})-N({h})',
        'mo': f'=IF({datev_ok},IF({c("date")}>={OPEN},(YEAR({c("date")})-{Y0})*12+MONTH({c("date")}),0),0)',
        'ok': f'=IF(AND({c("mo")}>0,{c("ai")}>0,{c("ci")}>0,{has},{numok}),1,0)',
        'ak': f'=IF({c("ok")}=1,{c("ai")},0)',
        'bal': f'=IF({c("ok")}<>1,"",ROUND({base}+{bal_sum},2))',
        'ka': f'=IF({c("ok")}<>1,0,{c("ai")}*{KM}+{c("mo")})',
        'kc': f'=IF({c("ok")}<>1,0,({kcode})*{KM}+{c("mo")})',
        'kp': (f'=IF(AND({c("ok")}=1,{c("pi")}>0,OR({S}={T_COST},{S}={T_PL}),{lc}>0),({c("pi")}*100+IF({S}={T_COST},{lc},{N_CC + 1}))'
               f'*{KM}+{c("mo")},0)'),
        'kf': (f'=IF(OR({c("ok")}<>1,INDEX(账户类型码,MAX(1,{c("ai")}))>4),0,({q}*100+{cfl})*{KM}+{c("mo")})'),
        'kr': f'=IF(AND({c("ok")}=1,{S}={T_REC},{c("hi")}>0),IF(INDEX(清单合同口径,MAX(1,{c("hi")}))=3,{q}*{KM}+{c("mo")},0),0)',
        'code': '=' + chain,
        'co': f'=IF({c("ci")}<1,"",INDEX(清单公司,{c("ci")})&"")',
        'tip': f'=IF({c("code")}=0,"",INDEX(提示,{c("code")})&"")',
    }


def build_fj(ws, ctx):
    hidden = [k for k, _ in FJH_SPEC]
    spec = FJ_SPEC + FJH_SPEC
    cmap = dict(FJc, **FJh)
    last = list_head(ws, spec, cmap, hidden, '资金台帐（所有公司、所有账户的收支混合登记）',
                     '一笔钱一行：日期、对方名称、账户名称、项目名称、明细科目、摘要、收入或支出，余额（灰）＝这个账户记到这一行的余额，公司（灰）'
                     '按账户带出来。明细科目决定这笔钱的另一边：收工程款冲那个项目合同的应收（对方名称＝合同方）、项目成本算那个项目的成本、'
                     '付供应商款冲【成本登记】的应付、往来款记对方的往来、自己账户之间转钱记「内部转账」（转出、转入各一行）。红字＝这一行'
                     '有问题（看右边），橙字＝注意。按账户、项目、对方名称、明细科目都可以用筛选看。不要在中间插行、删行（要删就清空内容）。',
                     {'date': 12, 'party': 18, 'acc': 13, 'pj': 15, 'cat': 13, 'memo': 26, 'inc': 13, 'exp': 13, 'bal': 14,
                      'inv': 7, 'note': 14, 'app': 8, 'co': 9, 'tip': 42}, TAB_GREEN, note_h=60)
    ws.column_dimensions['O'].width = 2
    for r in range(FJ0, FJ1 + 1):
        for k in FJ_INPUT:
            inp(ws, r, F(k), None, DATE if k == 'date' else (MONEY0 if k in ('inc', 'exp') else None))
        f = fj_formulas(r)
        for k, v in f.items():
            if k in hidden:
                helper(ws, r, F(k), v, INTF)
            else:
                auto(ws, r, F(k), v, MONEYF if k == 'bal' else None)
    finish(ws, cmap, hidden, FJ1, last, tipcol=F('tip'), book=1, used=[F('date'), F('acc'), F('inc'), F('exp')])
    dv(ws, '=L_账户', f'{F("acc")}{FJ0}:{F("acc")}{FJ1}')
    dv(ws, '=L_类别', f'{F("cat")}{FJ0}:{F("cat")}{FJ1}')
    dv(ws, '=L_项目', f'{F("pj")}{FJ0}:{F("pj")}{FJ1}', warn=True)
    dv(ws, '=L_往来', f'{F("party")}{FJ0}:{F("party")}{FJ1}', warn=True)
    dv(ws, '已开,未开,无,往来,报税,备用', f'{F("inv")}{FJ0}:{F("inv")}{FJ1}', warn=True)
    ws.freeze_panes = 'D4'
    for k in ('ka', 'kc', 'kp', 'kf', 'kr', 'amt', 'mo', 'ok', 'ci', 'ai', 'ki', 'ty', 'pi', 'ui', 'hi', 'code'):
        nm(f'资金_{k}', loc(ws.title, F(k), FJ0, FJ1), B)


# ===================================================================== 清单 (hidden)
def build_fl(ws, ctx):
    """col A..: mirrors of 工程合同 lists ([1]); fixed lists; drop-down list lengths; message texts (提示) at the far right"""
    ws.sheet_properties.tabColor = TAB_GRAY
    X = lambda s, c_, r: ctx.e(s, c_, r)
    hdr = {'A': '公司简称', 'B': '项目', 'C': '项目公司序', 'D': '往来单位', 'E': '往来对应公司序', 'F': '合同键', 'G': '合同兜底键',
           'H': '合同口径码', 'I': '合同公司序', 'K': '账户类型', 'L': '类别类型', 'M': '成本分类', 'N': '利润表项目', 'O': '税种',
           'P': '项目码清单', 'Q': '现金流量项目'}
    for k, v in hdr.items():
        head(ws, 3, k, v, helper=True)
    ws.cell(1, 1, '资金台帐 · 清单（从【工程合同】读的公司、项目、往来单位、合同，和固定的清单；下拉用，不要改）').font = F_SECTION
    for i in range(N_CO):
        r = 4 + i
        s = X(CS, COc['short'], CO0 + i)
        helper(ws, r, 'A', f'=IF({s}="","",{s}&"")')
    for i in range(N_PJ):
        r = 4 + i
        s = X(PJ, PJc['name'], PJ0 + i)
        helper(ws, r, 'B', f'=IF({s}="","",{s}&"")')
        helper(ws, r, 'C', f'=N({X(PJ, PJc["ci"], PJ0 + i)})', INTF)
    for i in range(N_UN):
        r = 4 + i
        s = X(UN, UNc['name'], UN0 + i)
        helper(ws, r, 'D', f'=IF({s}="","",{s}&"")')
        helper(ws, r, 'E', f'=N({X(UN, UNc["oi"], UN0 + i)})', INTF)
    for i in range(N_HT):
        r = 4 + i
        helper(ws, r, 'F', f'=N({X(HT, HTc["key"], HT0 + i)})', INTF)
        helper(ws, r, 'G', f'=N({X(HT, HTc["fb"], HT0 + i)})', INTF)
        helper(ws, r, 'H', f'=N({X(HT, HTc["bc"], HT0 + i)})', INTF)
        helper(ws, r, 'I', f'=N({X(HT, HTc["ci"], HT0 + i)})', INTF)
    for i, t in enumerate(ACC_TYPES):
        helper(ws, 4 + i, 'K', t)
    for i, t in enumerate(CAT_TYPES):
        helper(ws, 4 + i, 'L', t)
    for i, t in enumerate(COST_CLASSES):
        helper(ws, 4 + i, 'M', t)
    for i, t in enumerate(PL_ITEMS):
        helper(ws, 4 + i, 'N', t)
    for i, t in enumerate(TAX_KINDS):
        helper(ws, 4 + i, 'O', t)
    for i, t in enumerate(COST_CLASSES + PL_ITEMS + TAX_KINDS):
        helper(ws, 4 + i, 'P', t)
    for i, t in enumerate(CF_PICK):
        helper(ws, 4 + i, 'Q', t)
    nm('清单公司', loc(ws.title, 'A', 4, 4 + N_CO - 1), B)
    nm('清单项目', loc(ws.title, 'B', 4, 4 + N_PJ - 1), B)
    nm('清单项目公司序', loc(ws.title, 'C', 4, 4 + N_PJ - 1), B)
    nm('清单往来', loc(ws.title, 'D', 4, 4 + N_UN - 1), B)
    nm('清单往来对应公司序', loc(ws.title, 'E', 4, 4 + N_UN - 1), B)
    nm('清单合同键', loc(ws.title, 'F', 4, 4 + N_HT - 1), B)
    nm('清单合同兜底键', loc(ws.title, 'G', 4, 4 + N_HT - 1), B)
    nm('清单合同口径', loc(ws.title, 'H', 4, 4 + N_HT - 1), B)
    nm('清单合同公司序', loc(ws.title, 'I', 4, 4 + N_HT - 1), B)
    nm('清单账户类型', loc(ws.title, 'K', 4, 4 + len(ACC_TYPES) - 1), B)
    nm('清单类别类型', loc(ws.title, 'L', 4, 4 + len(CAT_TYPES) - 1), B)
    nm('清单成本分类', loc(ws.title, 'M', 4, 4 + N_CC - 1), B)
    nm('清单利润表项目', loc(ws.title, 'N', 4, 4 + len(PL_ITEMS) - 1), B)
    nm('清单税种', loc(ws.title, 'O', 4, 4 + len(TAX_KINDS) - 1), B)
    nm('清单现金流量', loc(ws.title, 'Q', 4, 4 + len(CF_PICK) - 1), B)
    nm('L_项目码', loc(ws.title, 'P', 4, 4 + N_CC + len(PL_ITEMS) + len(TAX_KINDS) - 1), B)
    nm('L_现金流量', loc(ws.title, 'Q', 4, 4 + len(CF_PICK) - 1), B)
    # settings from 工程合同 (开账日期) + list lengths for the drop-downs
    s = X(CS, SET_V, SETr['open'])
    items = [
        (OPEN, f'=IF(ISNUMBER({s}),INT({s}),DATE(2026,1,1))', DATE),
        (Y0, f'=YEAR({OPEN})', INTF),
    ]
    hidden_names(ws, items, 'S', 'T', B, row0=4)
    counts = [('n_账户', loc(FS, ACCc['name'], ACC0, ACC1)), ('n_类别', loc(FS, CATc['name'], CAT0, CAT1)),
              ('n_项目', loc(ws.title, 'B', 4, 4 + N_PJ - 1)), ('n_往来', loc(ws.title, 'D', 4, 4 + N_UN - 1)),
              ('n_公司', loc(ws.title, 'A', 4, 4 + N_CO - 1))]
    for i, (name, rng_) in enumerate(counts):
        r = 8 + i
        helper(ws, r, 'S', name)
        helper(ws, r, 'T', f'=IFERROR(LOOKUP(2,1/(LEN({rng_})>0),ROW({rng_}))-{ACC0 if "账户" in name or "类别" in name else 4}+1,0)', INTF)
        nm(name, f"'{ws.title}'!$T${r}", B)
    nm('L_账户', f"OFFSET('{FS}'!${ACCc['name']}${ACC0},0,0,MAX(1,n_账户),1)", B)
    nm('L_类别', f"OFFSET('{FS}'!${CATc['name']}${CAT0},0,0,MAX(1,n_类别),1)", B)
    nm('L_项目', f"OFFSET('{ws.title}'!$B$4,0,0,MAX(1,n_项目),1)", B)
    nm('L_往来', f"OFFSET('{ws.title}'!$D$4,0,0,MAX(1,n_往来),1)", B)
    nm('L_公司', f"OFFSET('{ws.title}'!$A$4,0,0,MAX(1,n_公司),1)", B)
    widths(ws, {'A': 12, 'B': 16, 'D': 16, 'K': 10, 'L': 10, 'M': 10, 'N': 14, 'P': 14, 'Q': 24, 'S': 10, 'T': 12, 'W': 6, 'X': 40})
    # every account's balance at the end of each block of 资金台帐 rows: a row's 余额 = the balance at the end of the block before
    # it + the account's rows of its own block up to itself (no formula refers to a whole column: one edit only redoes the rows below)
    ws.cell(2, CP_C0, f'余额检查点：每个账户（行）在资金台帐每 {BAL_B} 行末的余额（列）').font = F_SECTION
    W_, K_ = F('amt'), F('ak')
    for j in range(N_BLK - 1):
        col_ = CL(CP_C0 + j)
        a0, a1 = FJ0 + j * BAL_B, min(FJ1, FJ0 + (j + 1) * BAL_B - 1)
        head(ws, 3, col_, f'第{a1}行', helper=True)
        for i in range(N_ACC):
            r = CP_R0 + i
            prev = f'N(INDEX(账户期初,{i + 1}))' if j == 0 else f'{CL(CP_C0 + j - 1)}{r}'
            helper(ws, r, col_, f"={prev}+SUMIFS('{FJ}'!${W_}${a0}:${W_}${a1},'{FJ}'!${K_}${a0}:${K_}${a1},{i + 1})", MONEYF)


def finish_fl(ws):
    """message texts (after every formula of the book is written: the registry is complete)"""
    head(ws, 1, 'W', '码', helper=True)
    head(ws, 1, 'X', '提示文字', helper=True)
    msg_table(ws, B, 'W', 'X', 2, '提示')


def build_fund(wb, merged):
    import guide97
    ctx = Ctx(1, merged)
    ws = {}
    for name in FUND_ORDER:
        ws[name] = wb.create_sheet(name)
    guide97.guide_fund(ws[FG])
    build_fs(ws[FS], ctx)
    build_fj(ws[FJ], ctx)
    build_fl(ws[FL], ctx)
    finish_fl(ws[FL])
    date_widths(ws[FJ])
    for name in FUND_HIDDEN:
        ws[name].sheet_state = 'hidden'
    return ws
