"""A091 book 2 (资金台帐): 账户和类别, 期初往来, 资金台帐 (所有账户收支混合登记), 往来调整, 进项发票, 销项发票 (电子税务局导出整张贴),
账户余额; hidden: 往来单位镜像 (reads book 1's 往来单位 over the link: the drop-down lists), 资金计算 (one row per 资金台帐 /
往来调整 / 期初往来 row: the numbers the report book sums). The input tables hold typed values only."""
from openpyxl.utils import get_column_letter as CL
from base91 import *
import presets91 as P

B2 = 2


# ===================================================================== 账户和类别
def build_zzh(ws):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, '资金账户和收支类别（开始用以前填好，以后可以往下加）', 'I')
    note(ws, '①资金账户：所有收钱、付钱的账户（公户、老板私户、微信、现金…），期初余额填开账那天的。②收支类别：资金台帐每一笔选一个；'
             '类型决定怎么记：收款／付款＝冲往来单位的货款（客户付煤款、付供应商煤款、付平台运费、付火车运费…都选往来单位），费用／其他收入'
             '＝进利润表（选利润表项目），往来款＝借出、押金、备用金，借款＝借进来的钱（还款记支出），股东投入／股东取款，内部转账＝账户之间'
             '转（对方账户填转到哪个）。', 'I', height=64)
    section(ws, 3, '① 资金账户', 'A')
    section(ws, 3, '② 收支类别', 'F')
    heads_at(ws, 4, [('A', '账户名称'), ('B', '类型'), ('C', '期初余额\n（开账那天）'), ('D', '备注'), ('F', '类别名称'), ('G', '类型'),
                     ('H', '利润表项目\n（费用、其他收入才填）'), ('I', '备注')], height=34)
    for i in range(N_ACC):
        r = JR0 + i
        a = P.ACCOUNTS[i] if i < len(P.ACCOUNTS) else (None, None, None, None)
        inp(ws, r, 'A', a[0])
        inp(ws, r, 'B', a[1])
        inp(ws, r, 'C', a[2], MONEY0)
        inp(ws, r, 'D', a[3] or None)
    for i in range(N_CAT):
        r = JR0 + i
        a = P.CATEGORIES[i] if i < len(P.CATEGORIES) else (None, None, None, None)
        inp(ws, r, 'F', a[0])
        inp(ws, r, 'G', a[1])
        inp(ws, r, 'H', a[2] or None)
        inp(ws, r, 'I', a[3] or None)
    dv(ws, ','.join(ACC_TYPES), f'B{JR0}:B{ACC1}')
    dv(ws, ','.join(CAT_TYPES), f'G{JR0}:G{CAT1}')
    dv(ws, ','.join(PL_ITEMS), f'H{JR0}:H{CAT1}')
    nm('z账户名', loc(ZZH, 'A', JR0, ACC1), B2)
    nm('z类别名', loc(ZZH, 'F', JR0, CAT1), B2)
    widths(ws, {'A': 14, 'B': 10, 'C': 14, 'D': 20, 'E': 2, 'F': 18, 'G': 10, 'H': 14, 'I': 40})
    ws.freeze_panes = 'A5'


# ===================================================================== 往来单位镜像（从进销存读）
def build_wlm(ws, ctx):
    ws.sheet_state = 'hidden'
    ws['A1'] = '往来单位镜像（从【进销存】的往来单位读过来，下拉清单、认发票用；不要在这里改）'
    ws['A1'].font = F_SECTION
    for col_, h in (('A', '名称'), ('B', '类型'), ('C', '开票名称')):
        head(ws, 3, col_, h, helper=True)
    for i in range(N_WL):
        r = R0 + i
        for col_ in 'ABC':
            ws[f'{col_}{r}'] = f'=TRIM({ctx.e(WL, col_, r)}&"")'
    helper(ws, 1, 'E', f'=IF({isdate(ctx.e(JC, "B", SET["open"]))},INT({ctx.e(JC, "B", SET["open"])}),DATE(2026,1,1))', DATE_CN)
    helper(ws, 2, 'E', f'=TRIM({ctx.e(JC, "B", SET["name"])}&"")')
    nm('z开账', f"'{WLM}'!$E$1", B2)
    nm('z公司名', f"'{WLM}'!$E$2", B2)
    nm('z往来名', loc(WLM, 'A', R0, R0 + N_WL - 1), B2)
    nm('z往来类型', loc(WLM, 'B', R0, R0 + N_WL - 1), B2)
    nm('z开票名', loc(WLM, 'C', R0, R0 + N_WL - 1), B2)
    widths(ws, {'A': 20, 'B': 10, 'C': 30, 'E': 14})


# ===================================================================== 期初往来、资金台帐、往来调整
def build_qw(ws):
    list_sheet(ws, QW_SPEC, QWc, QW1, '期初往来：开账那天每个单位的余额（应收、应付、预付、预收、其他往来、借款、未收票、未开票、实收资本）',
               '一个单位一个项目一行，金额填正数（应付、预收也填正数）。未收票＝已经买了、还没收到的进项发票（价税合计）；未开票＝已经结算、'
               '还没开给客户的发票。实收资本不用填往来单位。资产负债表的未分配利润按开账那天倒算（资产－负债－实收资本）。',
               {'party': 22, 'item': 16, 'amt': 15, 'note': 40}, TAB_BLUE, fmts={'amt': MONEY0})
    dv(ws, '=L_z往来', f'{QWc["party"]}{R0}:{QWc["party"]}{QW1}', warn=True)
    dv(ws, ','.join(QW_ITEMS), f'{QWc["item"]}{R0}:{QWc["item"]}{QW1}')


def build_zj(ws):
    list_sheet(ws, ZJ_SPEC, ZJc, ZJ1, '资金台帐：所有账户的收钱、付钱混在一起记，一笔一行',
               '日期、账户、收入或支出、收支类别（决定怎么记）必填。收款、付款、往来款、借款要选往来单位（客户付的煤款选客户；付煤款选供应商的'
               '结算单位；付运费选运输平台；付火车运费选「铁路运费」…）。内部转账：对方账户填转到哪个账户（一笔记一行就好，不要两边各记）。'
               '退回来的钱记在同一个类别的另一边。分不清的报表本算「待查」。这张表不放公式；账户余额看【账户余额】。',
               {'date': 13, 'acct': 11, 'memo': 30, 'inc': 13, 'out': 13, 'cat': 14, 'party': 18, 'peer': 11, 'ref': 18, 'note': 22},
               TAB_ORANGE, fmts={'date': DATE_CN, 'inc': MONEY0, 'out': MONEY0})
    dv(ws, '=L_z账户', f'{ZJc["acct"]}{R0}:{ZJc["acct"]}{ZJ1}', warn=True)
    dv(ws, '=L_z类别', f'{ZJc["cat"]}{R0}:{ZJc["cat"]}{ZJ1}', warn=True)
    dv(ws, '=L_z往来', f'{ZJc["party"]}{R0}:{ZJc["party"]}{ZJ1}', warn=True)
    dv(ws, '=L_z账户', f'{ZJc["peer"]}{R0}:{ZJc["peer"]}{ZJ1}', warn=True)
    ws.freeze_panes = 'C4'


def build_tz(ws):
    list_sheet(ws, TZ_SPEC, TZc, TZ1, '往来调整：不经过账户的（折让、扣款、坏账核销）',
               '收入调整（客户）：客户结算以后又扣的、折让（冲应收，冲减收入）。成本调整（供应商、平台）：供应商扣款、运费扣款（冲应付，冲减成本）。'
               '坏账核销：收不回来的应收（记营业外支出）。其他往来核销：其他应收收不回来的。金额填正数。',
               {'date': 13, 'party': 20, 'ttype': 22, 'amt': 14, 'memo': 40}, TAB_ORANGE, fmts={'date': DATE_CN, 'amt': MONEY0})
    dv(ws, '=L_z往来', f'{TZc["party"]}{R0}:{TZc["party"]}{TZ1}', warn=True)
    dv(ws, ','.join(TZ_TYPES), f'{TZc["ttype"]}{R0}:{TZc["ttype"]}{TZ1}')


# ===================================================================== 进项发票、销项发票（电子税务局导出的整张表贴进来）
def build_fp(ws, kind):
    xx = kind == '销项'
    C = FPc
    other, ours = ('buy', 'sell') if xx else ('sell', 'buy')
    N1 = XX1 if xx else JX1
    ws.sheet_properties.tabColor = TAB_PURPLE
    title(ws, f'{kind}发票（电子税务局导出的整张表，从 A4 开始贴）', C['tip'])
    note(ws, f'电子税务局 → 发票业务 → 发票查询统计 → 全量发票查询，选「{"开具" if xx else "取得"}发票」导出，打开导出的表整张复制（表头一起），'
             '贴到这张表 A4（下一次导出接着往下贴，重复贴的同一张票只算一次；「发票基础信息」「发票明细」两种都可以，同一张票两种都贴了只算'
             f'基础信息那行）。右边自动认出开票日期、价税合计，按{"购方" if xx else "销方"}名称对到往来单位（往来单位表的开票名称、名称；'
             f'都对不上的找名称包含在里面的）；对不上的在「对应单位」手选。作废的不算，红字发票（负数）照算，开账以前开的不算'
             f'（开账那天{"还没开" if xx else "还没收到"}的填在【期初往来】）。'
             + ('运输平台开的运费发票也贴在这里，对到平台。' if not xx else ''), C['tip'], height=64)
    ws.freeze_panes = 'A4'
    c3 = ws.cell(3, 1, f'↓ 从这一格开始贴导出的整张表（A～{FP_LAST}，带表头）')
    c3.font = F_NOTE
    for c in range(1, CI(FP_LAST) + 1):
        ws.column_dimensions[CL(c)].width = 11
    ws.column_dimensions[CL(CI(FP_LAST) + 1)].width = 2
    labels = {'pick': '对应单位（手选；空＝自动）', 'party': '对应单位', 'date_u': '开票日期（认出来的）', 'total': '价税合计',
              'use': '计入', 'tip': '问题提示'}
    for k, h in FP_COLS:
        head(ws, 3, C[k], labels.get(k, h), helper=k in FP_HIDDEN)
    ws.row_dimensions[3].height = 40
    widths(ws, {C['pick']: 16, C['party']: 15, C['date_u']: 15, C['total']: 13, C['use']: 6, C['tip']: 44})
    for r in range(R0, N1 + 1):
        inp(ws, r, C['pick'])
    row = lambda r: f'$A{r}:${FP_LAST}{r}'
    lst, nml = 'z往来名', 'z开票名'
    for r in range(R0, N1 + 1):
        c = lambda k: f'{C[k]}{r}'
        f = {'is_hdr': f'=IF(AND(COUNTIF({row(r)},"开票日期")>0,COUNTIF({row(r)},"金额")+COUNTIF({row(r)},"价税合计")>0),1,0)'}
        for k in ('date', 'no', 'code', 'no2', 'buy', 'sell', 'amt', 'tax', 'total', 'status', 'kind', 'goods'):
            m = '0'
            for nm_ in reversed(FP_NAMES[k]):
                m = f'IFERROR(MATCH("{nm_}",{row(r)},0),{m})'
            prev = str(FP_DEFAULT[k]) if r == R0 else f'{C["p_" + k]}{r - 1}'
            f['p_' + k] = f'=IF({c("is_hdr")}=1,{m},{prev})'
        v = lambda k: f'IF({c("p_" + k)}=0,"",INDEX({row(r)},1,{c("p_" + k)}))'
        f.update({
            'no': f'=IF({c("is_hdr")}=1,"","#"&TRIM(IF({v("no")}&""<>"",{v("no")}&"",{v("code")}&""&{v("no2")}&"")))',
            'other': f'=IF({c("is_hdr")}=1,"",TRIM({v(other)}&""))',
            'ours': f'=IF({c("is_hdr")}=1,"",TRIM({v(ours)}&""))',
            'amt': f'=IF({c("is_hdr")}=1,0,{num(v("amt"))})',
            'tax': f'=IF({c("is_hdr")}=1,0,{num(v("tax"))})',
            'status': f'=IF({c("is_hdr")}=1,"",TRIM({v("status")}&""))',
            'kind': f'=IF({c("is_hdr")}=1,"",TRIM({v("kind")}&""))',
            'goods': f'=IF({c("is_hdr")}=1,"",TRIM({v("goods")}&""))',
            'fmt': f'=IF({c("p_goods")}>0,"明细","基础")',
            'data': (f'=IF({c("is_hdr")}=1,0,IF(AND({c("no")}<>"#",OR({c("amt")}<>0,{c("tax")}<>0,{num(v("total"))}<>0)),1,0))'),
            'date_u': f'=IF({c("data")}=0,"",{datev(v("date"))})',
            'total': f'=IF({c("data")}=0,0,IF({c("p_total")}>0,{num(v("total"))},{c("amt")}+{c("tax")}))',
            'key': f'=IF({c("data")}=0,"",{c("no")}&"|"&{c("goods")}&"|"&TEXT({c("amt")},"0.00")&"|"&TEXT({c("tax")},"0.00"))',
        })
        dup = 'FALSE' if r == R0 else f'COUNTIF(${C["key"]}${R0}:{C["key"]}{r - 1},{esc(c("key"))})>0'
        basic = (f'AND({c("fmt")}="明细",COUNTIFS(${C["no"]}${R0}:${C["no"]}${N1},{esc(c("no"))},${C["fmt"]}${R0}:${C["fmt"]}${N1},"基础",'
                 f'${C["data"]}${R0}:${C["data"]}${N1},1)>0)')
        void = f'ISNUMBER(FIND("作废",{c("status")}))'
        f['use'] = (f'=IF({c("data")}=0,0,IF(N({c("date_u")})=0,0,IF({c("date_u")}<z开账,0,IF({void},0,IF({dup},0,IF({basic},0,'
                    f'IF({c("party_i")}=0,0,1)))))))')
        pk = tr(c('pick'))
        contain = (f'IFERROR(LOOKUP(2,1/(({lst}<>"")*(LEN({lst})>=2)*ISNUMBER(SEARCH({lst},{c("other")}))),'
                   f'ROW({lst})-{R0 - 1}),0)')
        f['party_i'] = (f'=IF({c("data")}=0,0,IF({pk}<>"",IFERROR(MATCH({esc(pk)},{lst},0),0),IF({c("other")}="",0,'
                        f'IFERROR(MATCH({esc(c("other"))},{nml},0),IFERROR(MATCH({esc(c("other"))},{lst},0),{contain})))))')
        f['party'] = f'=IF({c("party_i")}=0,"",INDEX({lst},{c("party_i")})&"")'
        chain = codechain([
            (f'N({c("date_u")})=0', '"开票日期认不出来（这行不算）"'),
            (f'{c("date_u")}<z开账', '"（开账以前开的票，不算）"'),
            (void, '"（作废的票，不算）"'),
            (dup, '"（重复贴的，不算）"'),
            (basic, '"（这张票的基础信息已经贴了，明细不重复算）"'),
            (f'AND({pk}<>"",{c("party_i")}=0)', '"手选的单位不在往来单位表里"'),
            (f'{c("party_i")}=0', f'"{"购方" if xx else "销方"}名称对不上往来单位：在「对应单位」手选，或者在往来单位表填开票名称"'),
            (f'AND(z公司名<>"",{c("ours")}<>"",{c("ours")}<>z公司名)',
             f'"注意：{"销方" if xx else "购方"}不是本公司（是不是贴错了？{"进项发票要贴到【进项发票】" if xx else "销项发票要贴到【销项发票】"}）"'),
            (f'ABS({c("amt")}+{c("tax")}-{c("total")})>0.05', '"注意：金额＋税额≠价税合计"'),
        ], last='""')
        f['tip'] = f'=IF({c("is_hdr")}=1,"（表头）",IF({c("data")}=0,"",{chain}))'
        f['err'] = f'=IF(OR({c("tip")}="",LEFT({c("tip")},1)="（",LEFT({c("tip")},2)="注意"),0,1)'
        for k, val in f.items():
            if k in FP_HIDDEN:
                helper(ws, r, C[k], val, None if k in ('no', 'other', 'ours', 'status', 'kind', 'goods', 'fmt', 'key') else
                       (MONEYF if k in ('amt', 'tax') else INTF))
            else:
                auto(ws, r, C[k], val, {'date_u': DATE_CN, 'total': MONEYF, 'use': '"计入";"";"不算"'}.get(k))
    tipc = C['tip']
    cf_bad(ws, f'{tipc}{R0}:{tipc}{N1}', f'AND({tipc}{R0}<>"",LEFT({tipc}{R0},1)<>"（",LEFT({tipc}{R0},2)<>"注意")')
    cf_remind(ws, f'{tipc}{R0}:{tipc}{N1}', f'LEFT({tipc}{R0},2)="注意"')
    for k in FP_HIDDEN:
        ws.column_dimensions[C[k]].hidden = True
    dv(ws, '=L_z往来', f'{C["pick"]}{R0}:{C["pick"]}{N1}', warn=True)
    ws.auto_filter.ref = f'A3:{C["tip"]}{N1}'
    pre = 'xx' if xx else 'jx'
    for k in ('use', 'date_u', 'total', 'amt', 'tax', 'party_i', 'err', 'data'):
        nm(f'{pre}_{k}', loc(ws.title, C[k], R0, N1), B2)


# ===================================================================== 资金计算（hidden）
ZC_KEYS = ['e', 'd', 'a', 'cat', 't', 'it', 'p', 'pe', 'inc', 'out', 'net', 'cls', 'key', 'err']
TC_KEYS = ['e', 'd', 'p', 'tt', 'amt', 'err', 'key']
QC_KEYS = ['p', 'it', 'amt', 'err']
AC_KEYS = ['name', 'ok', 'open', 'tp']
CC_KEYS = ['name', 'ok', 't', 'it']


def build_zc(ws):
    """资金计算: 资金台帐 rows (columns A..), 往来调整, 期初往来, accounts, categories"""
    ws.sheet_state = 'hidden'
    X = q(ZJ)
    Zc = ZJc

    def zrow(i, rr, c):
        r = R0 + i - 1
        x = {k: f'{X}${Zc[k]}{r}' for k in Zc}
        e0 = f'AND({x["date"]}="",{x["acct"]}="",{x["inc"]}="",{x["out"]}="",{x["cat"]}="")'
        t = c('t')
        cls = codechain([
            (f'{c("e")}=0', 0), (f'OR({c("d")}=0,{c("a")}=0)', 11),
            (f'{tr(x["peer"])}<>""', f'IF(OR({c("pe")}=0,{c("pe")}={c("a")}),10,9)'),
            (f'OR({c("cat")}=0,{t}=0)', 10),
            (f'AND(OR({t}={CT["收款"]},{t}={CT["付款"]},{t}={CT["往来款"]},{t}={CT["借款"]}),{c("p")}=0)', 10),
            (f'{t}={CT["内部转账"]}', 10),
        ], last=t)
        return {
            'e': f'=IF({e0},0,1)',
            'd': f'=IF({c("e")}=0,0,{datev(x["date"])})',
            'a': f'=IF({c("e")}=0,0,{idx_of(x["acct"], "z账户名")})',
            'cat': f'=IF({c("e")}=0,0,{idx_of(x["cat"], "z类别名")})',
            't': f'=IF({c("cat")}=0,0,INDEX(zcc_t,{c("cat")}))',
            'it': f'=IF({c("cat")}=0,0,INDEX(zcc_it,{c("cat")}))',
            'p': f'=IF({c("e")}=0,0,{idx_of(x["party"], "z往来名")})',
            'pe': f'=IF({c("e")}=0,0,{idx_of(x["peer"], "z账户名")})',
            'inc': f'=IF({c("e")}=0,0,ROUND({num(x["inc"])},2))',
            'out': f'=IF({c("e")}=0,0,ROUND({num(x["out"])},2))',
            'net': f'={c("inc")}-{c("out")}',
            # class: 1..8 the category type, 9 = 内部转账 (对方账户 good), 10 = 待查 (money on the account, nowhere else),
            # 11 = not counted at all (no date / no account)
            'cls': f'={cls}',
            'key': f'=IF(OR({c("cls")}=0,{c("cls")}=11,{c("d")}<z开账),0,{c("d")}*100000+50000+{i})',
            'err': f'=IF({c("cls")}>=10,1,0)',
        }
    table(ws, 'zc', ZC_KEYS, N_ZJ, zrow, B2, fmts={'d': '0', 'key': '0'}, title_text='资金计算：资金台帐（一行对一行）')
    Tq = q(TZ)
    c0 = len(ZC_KEYS) + 2

    def trow(i, rr, c):
        r = R0 + i - 1
        x = {k: f'{Tq}${TZc[k]}{r}' for k in TZc}
        return {
            'e': f'=IF(AND({x["date"]}="",{x["party"]}="",{x["amt"]}=""),0,1)',
            'd': f'=IF({c("e")}=0,0,{datev(x["date"])})',
            'p': f'=IF({c("e")}=0,0,{idx_of(x["party"], "z往来名")})',
            'tt': f'=IF({c("e")}=0,0,IFERROR(MATCH({tr(x["ttype"])},{{{",".join(chr(34) + t + chr(34) for t in TZ_TYPES)}}},0),0))',
            'amt': f'=IF({c("e")}=0,0,ROUND({num(x["amt"])},2))',
            'err': f'=IF({c("e")}=0,0,IF(OR({c("d")}=0,{c("p")}=0,{c("tt")}=0,{c("d")}<z开账),1,0))',
            'key': f'=IF(OR({c("e")}=0,{c("err")}=1),0,{c("d")}*100000+40000+{i})',
        }
    table(ws, 'zt', TC_KEYS, N_TZ, trow, B2, c0=c0, fmts={'d': '0', 'key': '0'})
    Qq = q(QW)
    c1 = c0 + len(TC_KEYS) + 1

    def qrow(i, rr, c):
        r = R0 + i - 1
        x = {k: f'{Qq}${QWc[k]}{r}' for k in QWc}
        return {
            'p': f'={idx_of(x["party"], "z往来名")}',
            'it': f'=IFERROR(MATCH({tr(x["item"])},{{{",".join(chr(34) + t + chr(34) for t in QW_ITEMS)}}},0),0)',
            'amt': f'=ROUND({num(x["amt"])},2)',
            'err': (f'=IF(AND({tr(x["party"])}="",{tr(x["item"])}="",{x["amt"]}=""),0,IF(OR({c("it")}=0,'
                    f'AND({c("it")}<>{QI["实收资本"]},{c("p")}=0)),1,0))'),
        }
    table(ws, 'zq', QC_KEYS, N_QW, qrow, B2, c0=c1)
    A_ = q(ZZH)
    c2 = c1 + len(QC_KEYS) + 1

    def arow(i, rr, c):
        r = JR0 + i - 1
        return {
            'name': f'=TRIM({A_}$A{r}&"")',
            'ok': f'=IF({c("name")}="",0,IF(COUNTIF({A_}$A${JR0}:$A{r},{esc(c("name"))})>1,0,1))',
            'open': f'=ROUND(N({A_}$C{r}),2)',
            'tp': f'=IFERROR(MATCH({tr(A_ + "$B" + str(r))},{{{",".join(chr(34) + t + chr(34) for t in ACC_TYPES)}}},0),0)',
        }
    table(ws, 'zca', AC_KEYS, N_ACC, arow, B2, c0=c2, text_keys=('name',))
    c3 = c2 + len(AC_KEYS) + 1

    def crow(i, rr, c):
        r = JR0 + i - 1
        t = f'IFERROR(MATCH({tr(A_ + "$G" + str(r))},{{{",".join(chr(34) + t + chr(34) for t in CAT_TYPES)}}},0),0)'
        it = f'IFERROR(MATCH({tr(A_ + "$H" + str(r))},{{{",".join(chr(34) + t + chr(34) for t in PL_ITEMS)}}},0),0)'
        return {
            'name': f'=TRIM({A_}$F{r}&"")',
            'ok': f'=IF({c("name")}="",0,IF(COUNTIF({A_}$F${JR0}:$F{r},{esc(c("name"))})>1,0,1))',
            't': f'=IF({c("ok")}=0,0,{t})',
            'it': (f'=IF({c("ok")}=0,0,IF({it}>0,{it},IF({c("t")}={CT["费用"]},{PL_DEF[CT["费用"]]},'
                   f'IF({c("t")}={CT["其他收入"]},{PL_DEF[CT["其他收入"]]},0))))'),
        }
    table(ws, 'zcc', CC_KEYS, N_CAT, crow, B2, c0=c3, text_keys=('name',))
    for name, ref in (('L_z往来', 'z往来名'), ('L_z账户', 'z账户名'), ('L_z类别', 'z类别名')):
        nm(name, NAMES[ref][1], B2)


# ===================================================================== 账户余额（看的）
def build_zye(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    title(ws, '账户余额（到截止日期）', 'G')
    note(ws, '截止日期空着＝最后一笔的日期。余额＝期初＋收入－支出＋转进来的－转出去的（内部转账：资金台帐「对方账户」填了的那一笔，'
             '这个账户付出去、对方账户收到）。待查的那几笔照样算在账户上（报表本【数据检查】会列出来）。', 'G', height=40)
    plain(ws, 3, 'A', '截止日期')
    inp(ws, 3, 'B', None, DATE_CN)
    ws.merge_cells('C3:G3')
    ws['C3'] = '="到 "&TEXT(z余额止,"yyyy年m月d日")'
    ws['C3'].font = F_SECTION
    helper(ws, 1, 'J', f'=IF({isdate("$B$3")},INT($B$3),MAX(z开账,_xlfn.MAXIFS(zc_d,zc_e,1)))', DATE_CN)
    nm('z余额止', f"'{ZYE}'!$J$1", B2)
    heads_at(ws, 4, [('A', '账户'), ('B', '类型'), ('C', '期初余额'), ('D', '收入'), ('E', '支出'), ('F', '内部转入\n（对方账户是它的）'),
                     ('G', '余额')], height=32)
    for i in range(N_ACC):
        r = 5 + i
        okc = f'INDEX(zca_ok,{i + 1})'
        s = lambda k, cond: f'SUMIFS(zc_{k},{cond},zc_d,"<="&z余额止,zc_d,">="&z开账)'
        plain(ws, r, 'A', f'=IF({okc}=0,"",INDEX(zca_name,{i + 1}))')
        plain(ws, r, 'B', f'=IF({okc}=0,"",INDEX({loc(ZZH, "B", JR0, ACC1)},{i + 1})&"")')
        plain(ws, r, 'C', f'=IF({okc}=0,"",INDEX(zca_open,{i + 1}))', MONEYF)
        cin = f'zc_a,{i + 1},zc_cls,"<11"'
        cpe = f'zc_pe,{i + 1},zc_cls,9'
        plain(ws, r, 'D', f'=IF({okc}=0,"",{s("inc", cin)})', MONEYF)
        plain(ws, r, 'E', f'=IF({okc}=0,"",{s("out", cin)})', MONEYF)
        plain(ws, r, 'F', f'=IF({okc}=0,"",{s("out", cpe)}-{s("inc", cpe)})', MONEYF)
        plain(ws, r, 'G', f'=IF({okc}=0,"",C{r}+D{r}-E{r}+F{r})', MONEYF)
    r = 5 + N_ACC
    total(ws, r, 'A', '合计')
    for col_ in 'CDEFG':
        total(ws, r, col_, f'=SUM({col_}5:{col_}{r - 1})', MONEYF)
    widths(ws, {'A': 14, 'B': 10, 'C': 15, 'D': 15, 'E': 15, 'F': 15, 'G': 15})
    ws.freeze_panes = 'A5'
