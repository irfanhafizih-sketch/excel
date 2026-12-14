"""Report book, part 2: 资金汇总, 往来跟进, 往来对账单, 发票跟踪, 固定资产折旧, 进销存, 销售分析."""
from rbase import *
from r_ledger import ydm, ydy, NCH, WL

DATE_FMT = 'yyyy-mm-dd'


# ===================================================================== 资金汇总
def build_zjh(ws):
    ws.sheet_properties.tabColor = TAB_GREEN
    top(ws, '资金汇总', 'O', '每个账户：月初、本月收入、支出、转入（从自己别的账户转来）、转出、月末；下面两块是选的那一年每个月进来、付出去的钱（含转账）。'
                          + ('首页选了公司就只看那家公司的账户。' if MULTI else ''), 32)
    r0 = 4
    cols = [('A', '账户', lambda i: f'INDEX(zhd_name,{i})&""', None, False)]
    if MULTI:
        cols.append(('B', '公司', lambda i: f'IFERROR(INDEX(lb_co_name,INDEX(zhd_co,{i}))&"","")', None, False))
    nxt = 'C' if MULTI else 'B'
    from layout import col_no
    k0 = col_no(nxt)
    spec_ = [('类型', lambda i: f'CHOOSE(MAX(1,INDEX(zhd_type,{i})),{",".join(chr(34) + t + chr(34) for t in ACC_TYPES)})', None, False),
             ('月初余额', lambda i: f'INDEX(zhd_balM,{i})', MONEY, True),
             ('本月收入', lambda i: f'INDEX(zhd_min,{i})', MONEY, True),
             ('本月支出', lambda i: f'INDEX(zhd_mout,{i})', MONEY, True),
             ('转入', lambda i: f'INDEX(zhd_mtin,{i})', MONEY, True),
             ('转出', lambda i: f'INDEX(zhd_mtout,{i})', MONEY, True),
             ('月末余额', lambda i: f'INDEX(zhd_balE,{i})', MONEY, True),
             ('年初余额', lambda i: f'INDEX(zhd_balB,{i})', MONEY, True),
             ('本年收入', lambda i: f'INDEX(zhd_yin,{i})', MONEY, True),
             ('本年支出', lambda i: f'INDEX(zhd_yout,{i})', MONEY, True),
             ('本年转入', lambda i: f'INDEX(zhd_ytin,{i})', MONEY, True),
             ('本年转出', lambda i: f'INDEX(zhd_ytout,{i})', MONEY, True)]
    for i, (h, fn, fmt, sm) in enumerate(spec_):
        cols.append((CL(k0 + i), h, fn, fmt, sm))
    first, last = table(ws, r0, cols, N_ACC, 'zhd_c', 'Z')
    widths(ws, {'A': 16, 'B': 15})
    for c_, h, fn, fmt, sm in cols[1:]:
        if fmt:
            ws.column_dimensions[c_].width = 14
    rows = {'acc0': first}
    x = last + 2
    for blk, key, lab in (('in', 'in', '每个月进来的钱（收入＋转入）'), ('out', 'out', '每个月付出去的钱（支出＋转出）')):
        section(ws, x, f'{"②" if blk == "in" else "③"} {lab}（{{}}年）'.replace('{}', '"&选年&"'), 'A')
        ws.cell(x, 1).value = f'="{"②" if blk == "in" else "③"} {lab}（"&选年&"年）"'
        x += 1
        head(ws, x, 'A', '账户')
        head(ws, x, 'B', '本年合计')
        mon_hdr(ws, x, 3)
        rows[blk + '_h'] = x
        x += 1
        total(ws, x, 'A', '合计')
        rows[blk + '_t'] = x
        for k in range(1, 13):
            c_ = CL(2 + k)
            total(ws, x, c_, f'=SUM({c_}{x + 1}:{c_}{x + N_ACC})', MONEY)
        total(ws, x, 'B', f'=SUM(B{x + 1}:B{x + N_ACC})', MONEY)
        x += 1
        hc = 'AA' if blk == 'in' else 'AB'
        listing(ws, x, N_ACC, 'zhd_c', hc, [('A', lambda i: f'INDEX(zhd_name,{i})&""', None)] + [
            (CL(2 + k), (lambda kk: lambda i: f'IF(选月<{kk},"",INDEX(zhd_{key}{kk},{i}))')(k), MONEY) for k in range(1, 13)])
        for r_ in range(x, x + N_ACC):
            auto(ws, r_, 'B', f'=IF(${hc}{r_}=0,"",SUM(C{r_}:N{r_}))', MONEY)
        lined(ws, f'A{x}:N{x + N_ACC - 1}', f'${hc}{x}>0')
        x += N_ACC + 1
    for k in range(3, 15):
        if (ws.column_dimensions[CL(k)].width or 0) < 13:
            ws.column_dimensions[CL(k)].width = 13
    ROWS['zjh'] = rows
    landscape(ws)


# ===================================================================== 往来跟进
def build_wlg(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    top(ws, '往来跟进', 'N', '① 客户欠我们的（应收；负数＝先收的预收），账龄按最近卖的货算，超过账期＝账期以前卖的还没收的；② 我们欠供应商的（应付；负数＝先付的预付）；'
                          '③ 押金、借支这些其他往来；④ 借款。每块最上面是合计，点下面的链接跳过去。', 44)
    n = DW_T.n
    x = 3
    links = {}
    blocks = []
    jump_row = x
    x += 1
    # ① 应收
    rows = {}
    cols = [('A', '客户', lambda i: f'INDEX(wld_name,{i})&""', None, False),
            ('B', '年初余额', lambda i: f'INDEX(wld_hB,{i})', MONEY, True),
            ('C', '本年卖的', lambda i: f'INDEX(wld_ysale,{i})', MONEY, True),
            ('D', '本年收的', lambda i: f'INDEX(wld_yrec,{i})', MONEY, True),
            ('E', '月末欠款', lambda i: f'INDEX(wld_hE,{i})', MONEY, True),
            ('F', '30 天以内', lambda i: f'INDEX(wld_a30,{i})', MONEY, True),
            ('G', '31～60 天', lambda i: f'INDEX(wld_a60,{i})', MONEY, True),
            ('H', '61～90 天', lambda i: f'INDEX(wld_a90,{i})', MONEY, True),
            ('I', '90 天以上', lambda i: f'INDEX(wld_a90p,{i})', MONEY, True),
            ('J', '超过账期', lambda i: f'INDEX(wld_over,{i})', MONEY, True),
            ('K', '账期（天）', lambda i: f'INDEX(wld_term,{i})', INT, False),
            ('L', '最后收款日', lambda i: f'IF(INDEX(wld_lastr,{i})=0,"",INDEX(wld_lastr,{i}))', DATE_FMT, False)]
    section(ws, x, '① 应收账款（客户）', 'A')
    rows['ar_h'] = x
    x += 1
    f1, l1 = table(ws, x, cols, n, 'wld_cAR', 'Y')
    cf_bad(ws, f'J{f1}:J{l1}', f'AND(ISNUMBER(J{f1}),J{f1}>0.005)')
    rows['ar0'], rows['ar1'] = f1, l1
    x = l1 + 2
    # ② 应付
    section(ws, x, '② 应付账款（供应商）', 'A')
    rows['ap_h'] = x
    x += 1
    cols = [('A', '供应商', lambda i: f'INDEX(wld_name,{i})&""', None, False),
            ('B', '年初欠他', lambda i: f'-INDEX(wld_hB,{i})', MONEY, True),
            ('C', '本年买的', lambda i: f'INDEX(wld_ybuy,{i})', MONEY, True),
            ('D', '本年费用登记', lambda i: f'INDEX(wld_yadj,{i})', MONEY, True),
            ('E', '本年付的', lambda i: f'INDEX(wld_ypay,{i})', MONEY, True),
            ('F', '月末欠他', lambda i: f'-INDEX(wld_hE,{i})', MONEY, True),
            ('G', '最近 30 天买的', lambda i: f'INDEX(wld_p30,{i})', MONEY, True),
            ('H', '超过账期', lambda i: f'INDEX(wld_pover,{i})', MONEY, True),
            ('I', '账期（天）', lambda i: f'INDEX(wld_term,{i})', INT, False)]
    f2, l2 = table(ws, x, cols, n, 'wld_cAP', 'Z')
    rows['ap0'], rows['ap1'] = f2, l2
    x = l2 + 2
    # ③ 其他往来
    section(ws, x, '③ 其他往来（押金、借支、个人往来；正数＝他欠我们，负数＝我们欠他）', 'A')
    rows['o_h'] = x
    x += 1
    cols = [('A', '单位', lambda i: f'INDEX(wld_name,{i})&""', None, False),
            ('B', '类型', lambda i: f'CHOOSE(INDEX(wld_tc,{i}),{",".join(chr(34) + t + chr(34) for t in UNIT_TYPES)})', None, False),
            ('C', '年初', lambda i: f'INDEX(wld_oB,{i})+IF(INDEX(wld_tc,{i})>=4,INDEX(wld_hB,{i}),0)', MONEY, True),
            ('D', '月末', lambda i: f'INDEX(wld_oE,{i})+IF(INDEX(wld_tc,{i})>=4,INDEX(wld_hE,{i}),0)', MONEY, True)]
    f3, l3 = table(ws, x, cols, n, 'wld_cO', 'AA')
    rows['o0'], rows['o1'] = f3, l3
    x = l3 + 2
    # ④ 借款
    section(ws, x, '④ 借款（负数＝我们借的还没还，正数＝借出去的）', 'A')
    rows['l_h'] = x
    x += 1
    cols = [('A', '单位', lambda i: f'INDEX(wld_name,{i})&""', None, False),
            ('B', '年初', lambda i: f'INDEX(wld_lB,{i})', MONEY, True),
            ('C', '月末', lambda i: f'INDEX(wld_lE,{i})', MONEY, True)]
    f4, l4 = table(ws, x, cols, n, 'wld_cL', 'AB')
    rows['l0'], rows['l1'] = f4, l4
    for col_, key, lab in (('A', 'ar_h', '① 应收'), ('C', 'ap_h', '② 应付'), ('E', 'o_h', '③ 其他往来'), ('G', 'l_h', '④ 借款')):
        jump(ws, jump_row, col_, lab, f"'{WLG}'!A{rows[key]}")
    widths(ws, {'A': 20, 'B': 14, 'C': 14, 'D': 14, 'E': 14, 'F': 14, 'G': 14, 'H': 14, 'I': 13, 'J': 13, 'K': 11, 'L': 12})
    ROWS['wlg'] = rows
    landscape(ws)


# ===================================================================== 往来对账单
DZ_SRC = []              # (code, mirror, amount key, sign, unit key, date key, label, text fn)


def dz_sources(r):
    """每个改变往来单位余额的来源（期初另算）：(编号, 镜像, 金额, 正负, 单位栏, 日期栏, 名称)"""
    out = []
    if HAS_INV:
        out.append((1, XSM, 'sa', 1, 'ui', 'du', '销售'))
        out.append((2, CGM, 'pa', -1, 'ui', 'du', '采购'))
    out.append((3, ZJM, 'v', -1, 'e2', 'du', '收付款'))
    out.append((4, FYM_, 'fa', -1, 'ui', 'du', '费用登记'))
    out.append((5, TZM, 'ta', -1, 'ui', 'du', '往来调整'))
    if HAS_FA:
        out.append((6, ZCM, 'zacq', -1, 'ze2', 'du', '买资产'))
    if HAS_SVC:
        out.append((7, SVM, 'sa', 1, 'ui', 'du', SV))
    if HAS_PROJ:
        out.append((8, PJM, 'rv', 1, 'ui', 'ddu', '项目交付'))
    return out


def build_dz(ws, r):
    """选一个往来单位、起止日期：期初余额、每一笔（按日期）、逐行余额、期末余额、大写"""
    ws.sheet_properties.tabColor = TAB_ORANGE
    title(ws, '=报_帐套名称&" · 往来对账单"', 'H')
    note(ws, '黄格选往来单位（下拉）和起止日期（空着＝首页那一年 1 月 1 日到首页那个月底）。余额正数＝他欠我们，负数＝我们欠他。'
             '销售、采购按单号一行一个商品；收款付款按资金台帐一笔一行。', 'H', height=32)
    plain(ws, 3, 'A', '往来单位')
    inp(ws, 3, 'B')
    plain(ws, 3, 'C', '起始日期')
    inp(ws, 3, 'D', None, DATE_FMT)
    plain(ws, 3, 'E', '截止日期')
    inp(ws, 3, 'F', None, DATE_FMT)
    dv_list(ws, '=dz_list', 'B3')
    widths(ws, {'A': 12, 'B': 22, 'C': 12, 'D': 14, 'E': 30, 'F': 18, 'G': 14, 'H': 16})
    hn = [('对账_单位', "=IFERROR(MATCH(TRIM('往来对账单'!$B$3&\"\"),wld_name,0),0)", INT),
          ('对账_起', f"=IF(ISNUMBER('往来对账单'!$D$3),INT('往来对账单'!$D$3),MAX(开账日期,年初))", DATE),
          ('对账_止', f"=IF(ISNUMBER('往来对账单'!$F$3),INT('往来对账单'!$F$3),月末)", DATE)]
    hidden_names(ws, hn, 'Y', 'Z')
    srcs = dz_sources(r)
    # each source mirror gets a sort key (0 = not on the statement): 日期×1E5 + 来源×1E4 + 行
    keyname = {}
    for code_, sh, amt, sgn, uk, dk, lab in srcs:
        extra_cond = {ZJM: f'{{k2}}={UNIT},', ZCM: f'{{zk2}}={UNIT},'}.get(sh, '')
        fn = (lambda sh_, amt_, uk_, dk_, code__, ec: lambda x: (
            f'=IF(AND({ec.format(k2=mc(sh_, "k2", x) if sh_ == ZJM else "", zk2=mc(sh_, "zk2", x) if sh_ == ZCM else "")}'
            f'{mc(sh_, uk_, x)}=对账_单位,对账_单位>0,{mc(sh_, dk_, x)}>=对账_起,{mc(sh_, dk_, x)}<=对账_止,{mc(sh_, amt_, x)}<>0),'
            f'{mc(sh_, dk_, x)}*100000+{code__}*10000+A{x},0)'))(sh, amt, uk, dk, code_, extra_cond)
        extra(ws.parent[sh], sh, [('dzk', fn)])
        keyname[code_] = mr(sh, 'dzk')
    # 期初余额 (before 对账_起) and 期末 (to 对账_止)
    def bal(cmp, d):
        parts = ['IF(对账_单位>0,INDEX(dwm_uh,对账_单位),0)']
        for code_, sh, amt, sgn, uk, dk, lab in srcs:
            ex = {ZJM: f',zjm_k2,{UNIT}', ZCM: f',zcm_zk2,{UNIT}'}.get(sh, '')
            parts.append(f'{"-" if sgn < 0 else "+"}SUMIFS({mr(sh, amt)},{mr(sh, uk)},对账_单位,{mr(sh, dk)},"{cmp}"&{d}{ex})')
        return ''.join(parts)
    plain(ws, 5, 'A', '期初余额')
    auto(ws, 5, 'B', f'=IF(对账_单位=0,"",{bal("<", "对账_起")})', MONEY)
    plain(ws, 5, 'C', '（起始日期以前）')
    heads(ws, 7, 'A', ['日期', '来源', '单号', '数量', '摘要', '增加（他欠我们）', '减少', '余额'])
    N = 300 if not SMALL else 40
    r0 = 8
    hk, hs = 'J', 'K'                       # hidden: sort key, source row
    for k in range(N):
        x = r0 + k
        prev = f'{hk}{x - 1}' if k else '0'
        mins = ','.join(f'IF(_xlfn.MINIFS({keyname[c]},{keyname[c]},">"&{prev})=0,9E+15,_xlfn.MINIFS({keyname[c]},{keyname[c]},">"&{prev}))'
                        for c in keyname)
        helper(ws, x, hk, f'=IF(对账_单位=0,0,IF(AND({k}>0,{prev}=0),0,IF(MIN({mins})>=9E+15,0,MIN({mins}))))', '0')
        key = f'{hk}{x}'
        src = f'INT(MOD({key},100000)/10000)'
        row = f'MOD({key},10000)'
        helper(ws, x, hs, f'=IF({key}=0,0,{row})', INT)
        auto(ws, x, 'A', f'=IF({key}=0,"",INT({key}/100000))', DATE_FMT)
        labs = {c: l for c, _, _, _, _, _, l in srcs}
        auto(ws, x, 'B', f'=IF({key}=0,"",CHOOSE({src},' + ','.join(f'"{labs.get(c, "")}"' for c in range(1, 9)) + '))')
        # amounts (signed: + = 他欠我们 increases)
        amt_terms = []
        for code_, sh, amt, sgn, uk, dk, lab in srcs:
            amt_terms.append(f'IF({src}={code_},{"-" if sgn < 0 else ""}INDEX({mr(sh, amt)},{row}),0)')
        signed = '+'.join(amt_terms)
        helper(ws, x, 'L', f'=IF({key}=0,0,{signed})', MONEY)
        auto(ws, x, 'F', f'=IF({key}=0,"",IF(L{x}>0,L{x},""))', MONEY)
        auto(ws, x, 'G', f'=IF({key}=0,"",IF(L{x}<0,-L{x},""))', MONEY)
        auto(ws, x, 'H', f'=IF({key}=0,"",N({"B5" if k == 0 else f"H{x - 1}"})+L{x})', MONEY)
        # 单号 / 数量 / 摘要 from the entry book
        no_t, qty_t, memo_t = [], [], []
        for code_, sh, amt, sgn, uk, dk, lab in srcs:
            t = MIRRORS[sh]['t']
            rr = lambda k_: r.rng(t.sheet, t.c[k_], t.r0, t.r1)
            nk = 'no' if 'no' in t.c else ('code' if sh == PJM else None)
            if nk:
                no_t.append(f'IF({src}={code_},INDEX({rr(nk)},{row})&"","")')
            if 'qty' in t.c:
                qty_t.append((code_, f'IF({src}={code_},N(INDEX({rr("qty")},{row})),0)'))
            if 'iname' in t.c:
                memo_t.append(f'IF({src}={code_},INDEX({rr("iname")},{row})&"","")')
            elif 'memo' in t.c:
                memo_t.append(f'IF({src}={code_},INDEX({rr("memo")},{row})&"","")')
            elif 'content' in t.c:
                memo_t.append(f'IF({src}={code_},INDEX({rr("content")},{row})&"","")')
            elif 'name' in t.c:
                memo_t.append(f'IF({src}={code_},INDEX({rr("name")},{row})&"","")')
        auto(ws, x, 'C', f'=IF({key}=0,"",{"&".join(no_t) or chr(34) * 2})')
        if qty_t:
            has_q = 'OR(' + ','.join(f'{src}={c_}' for c_, _ in qty_t) + ')'
            auto(ws, x, 'D', f'=IF({key}=0,"",IF({has_q},{"+".join(f for _, f in qty_t)},""))', NUM)
        else:
            auto(ws, x, 'D', None, NUM)
        auto(ws, x, 'E', f'=IF({key}=0,"",{"&".join(memo_t) or chr(34) * 2})')
    for c_ in (hk, hs, 'L'):
        ws.column_dimensions[c_].hidden = True
    lined(ws, f'A{r0}:H{r0 + N - 1}', f'${hk}{r0}>0')
    xe = r0 + N
    total(ws, xe, 'A', '本期合计')
    total(ws, xe, 'F', f'=SUM(F{r0}:F{xe - 1})', MONEY)
    total(ws, xe, 'G', f'=SUM(G{r0}:G{xe - 1})', MONEY)
    total(ws, xe + 1, 'A', '期末余额')
    total(ws, xe + 1, 'B', f'=IF(对账_单位=0,"",{bal("<=", "对账_止")})', MONEY)
    plain(ws, xe + 1, 'C', '大写')
    auto(ws, xe + 1, 'E', f'=IF(对账_单位=0,"",{cn_upper(f"N(B{xe + 1})")})')
    plain(ws, xe + 3, 'A', '我方（签章）：')
    plain(ws, xe + 3, 'E', '对方（签章）：')
    nm('dz_list', f"'{WLD}'!$B${D0}:$B${D0 + DW_T.n - 1}")
    ROWS['dz'] = dict(r0=r0, n=N, end=xe)
    landscape(ws, portrait=True)
    PRINT[DZ] = f"'{DZ}'!$A$1:$H${xe + 3}"


# ===================================================================== 发票跟踪
def build_fpg(ws):
    ws.sheet_properties.tabColor = TAB_ORANGE
    top(ws, '发票跟踪', 'H', '① 客户：要开票的销售（销售登记「是否开票」＝是）加期初未开票，减已开（发票登记的开出）＝还没开的；② 供应商：要收票的（' + ('采购「是否收票」＝是，加上' if HAS_INV else '') + '默认开票＝是的单位的费用登记、资金台帐付的费用）减已收＝还没收的。'
                          '都算到首页选的那个月底' + ('，按首页选的公司' if MULTI else '') + '。', 32)
    n = DW_T.n
    rows = {}
    x = 4
    section(ws, x, '① 开给客户的发票', 'A')
    x += 1
    cols = [('A', '客户', lambda i: f'INDEX(wld_name,{i})&""', None, False),
            ('B', '期初未开票', lambda i: f'INDEX(wld_ni0,{i})', MONEY, True),
            ('C', '要开票的销售（累计）', lambda i: f'INDEX(wld_needi,{i})', MONEY, True),
            ('D', '已开（累计）', lambda i: f'INDEX(wld_gotI,{i})', MONEY, True),
            ('E', '还没开', lambda i: f'INDEX(wld_ni0,{i})+INDEX(wld_needi,{i})-INDEX(wld_gotI,{i})', MONEY, True),
            ('F', '本月要开', lambda i: f'INDEX(wld_myi,{i})', MONEY, True),
            ('G', '本月已开', lambda i: f'INDEX(wld_mgi,{i})', MONEY, True)]
    f1, l1 = table(ws, x, cols, n, 'wld_cI', 'Y')
    cf_bad(ws, f'E{f1}:E{l1}', f'AND(ISNUMBER(E{f1}),E{f1}>0.005)')
    rows['i0'], rows['i1'], rows['it'] = f1, l1, f1 - 1
    x = l1 + 2
    section(ws, x, '② 供应商开给我们的发票', 'A')
    x += 1
    cols = [('A', '供应商', lambda i: f'INDEX(wld_name,{i})&""', None, False),
            ('B', '期初未收票', lambda i: f'INDEX(wld_nr0,{i})', MONEY, True),
            ('C', '要收票的采购、费用（累计）' if HAS_INV else '要收票的费用（累计）', lambda i: f'INDEX(wld_needr,{i})', MONEY, True),
            ('D', '已收（累计）', lambda i: f'INDEX(wld_gotR,{i})', MONEY, True),
            ('E', '还没收', lambda i: f'INDEX(wld_nr0,{i})+INDEX(wld_needr,{i})-INDEX(wld_gotR,{i})', MONEY, True),
            ('F', '本月要收', lambda i: f'INDEX(wld_myr,{i})', MONEY, True),
            ('G', '本月已收', lambda i: f'INDEX(wld_mgr,{i})', MONEY, True)]
    f2, l2 = table(ws, x, cols, n, 'wld_cR', 'Z')
    cf_bad(ws, f'E{f2}:E{l2}', f'AND(ISNUMBER(E{f2}),E{f2}>0.005)')
    rows['r0'], rows['r1'], rows['rt'] = f2, l2, f2 - 1
    widths(ws, {'A': 22, 'B': 13, 'C': 16, 'D': 14, 'E': 14, 'F': 13, 'G': 13})
    ROWS['fpg'] = rows
    landscape(ws, portrait=True)


# ===================================================================== 固定资产折旧
def build_zjb(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    top(ws, '固定资产折旧', 'L', '每件资产：原值、月折旧、本月和本年提的折旧、月末累计折旧和净值（已经处置的是 0）。', 28)
    n = ZC_T.n
    hc = 'Y'
    x = 4
    g = lambda k, i: f'INDEX(zcm_{k},{i})'
    on = lambda i: f'AND({g("ok", i)}=1,OR({g("bm", i)}<=末序))'
    disp = lambda i: f'AND({g("dm", i)}>=1,{g("dm", i)}<=末序)'
    months = lambda i, a, b: f'MAX(0,MIN({g("ze", i)},{b})-MAX({g("sm", i)},{a})+1)'
    cols = [('A', '编号', lambda i: f'{g("code", i)}&""', None, False),
            ('B', '名称', lambda i: f'{g("name", i)}&""', None, False),
            ('C', '类别', lambda i: f'{g("cat", i)}&""', None, False),
            ('D', '购置日期', lambda i: f'{g("du", i)}', DATE_FMT, False),
            ('E', '原值', lambda i: f'{g("costu", i)}', MONEY, True),
            ('F', '月折旧', lambda i: f'{g("zm", i)}', MONEY, False),
            ('G', '本月折旧', lambda i: f'{g("zm", i)}*{months(i, "本月序", "本月序")}', MONEY, True),
            ('H', '本年折旧', lambda i: f'{g("zm", i)}*{months(i, "年起序", "末序")}', MONEY, True),
            ('I', '月末累计折旧', lambda i: f'IF({disp(i)},0,{g("a0", i)}+{g("zcE", i)})', MONEY, True),
            ('J', '月末净值', lambda i: f'IF({disp(i)},0,{g("costu", i)}-{g("a0", i)}-{g("zcE", i)})', MONEY, True),
            ('K', '状态', lambda i: (f'IF({disp(i)},"已处置",IF({g("bm", i)}>末序,"还没买",IF(AND({g("em", i)}>0,{g("em", i)}<=末序),'
                                     f'"已提足","在用")))'), None, False)]
    nm('zcf_c', f"'{ZJB}'!$X${x + 2}:$X${x + 1 + n}")
    for k in range(n):
        xx = x + 2 + k
        helper(ws, xx, 'W', f'=IF(INDEX(zcm_ok,{k + 1})=1,1,0)', INT)
        helper(ws, xx, 'X', f'=W{xx}' if k == 0 else f'=X{xx - 1}+W{xx}', INT)
    first, last = table(ws, x, cols, n, 'zcf_c', hc)
    for c_ in ('W', 'X'):
        ws.column_dimensions[c_].hidden = True
    widths(ws, {'A': 10, 'B': 20, 'C': 10, 'D': 12, 'E': 14, 'F': 12, 'G': 12, 'H': 13, 'I': 14, 'J': 14, 'K': 9})
    ROWS['zjb'] = dict(first=first, last=last)
    landscape(ws)


# ===================================================================== 进销存
def build_jxc(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    locs = list(range(1, NLOC + 1))
    last_col = CL(13 + NLOC + 1)
    top(ws, '进销存', last_col, '每个商品本月：月初、入库、出库、月末（数量、金额），成本按每个商品每月一次加权平均（单价＝(月初金额＋本月入库金额)÷(月初数量＋入库数量)）；'
                                '右边是月末各位置的数量。月末数量低于安全库存是橙色，负数（卖的比进的多，查漏记的进货）是红色。', 32)
    n = SP_T.n
    hc = 'AZ'
    pos = lambda i: f'(({i})-1)*{N_MON}+本月序'
    ch = lambda k, i: f'IF(本月序<1,0,INDEX(chd_{k},{pos(i)}))'
    loc_q = lambda i, L: (f'INDEX(spm_q0_{L},{i})+SUMIFS(cgm_pq,cgm_ii,{i},cgm_li,{L},cgm_mi,"<="&末序)'
                          f'-SUMIFS(xsm_sq,xsm_ii,{i},xsm_li,{L},xsm_mi,"<="&末序)'
                          f'+SUMIFS(ktm_qin,ktm_ii,{i},ktm_lti,{L},ktm_mi,"<="&末序)-SUMIFS(ktm_qout,ktm_ii,{i},ktm_lfi,{L},ktm_mi,"<="&末序)'
                          + (f'+SUMIFS(scm_pq,scm_ii,{i},scm_li,{L},scm_mi,"<="&末序)-SUMIFS(scm_sq,scm_ii,{i},scm_li,{L},scm_mi,"<="&末序)'
                             if HAS_PROD else ''))
    cols = [('A', '编码', lambda i: f'INDEX(spm_code,{i})&""', None, False),
            ('B', '商品', lambda i: f'INDEX(spm_name,{i})&""', None, False),
            ('C', '规格', lambda i: f'INDEX(spm_spec,{i})&""', None, False),
            ('D', '单位', lambda i: f'INDEX(spm_unit,{i})&""', None, False),
            ('E', '月初数量', lambda i: ch('oq', i), NUM, True),
            ('F', '月初金额', lambda i: ch('ov', i), MONEY, True),
            ('G', '入库数量', lambda i: f'{ch("iq", i)}+{ch("fq", i)}', NUM, True),
            ('H', '入库金额', lambda i: f'{ch("iv", i)}+{ch("fq", i)}*{ch("avg", i)}', MONEY, True),
            ('I', '出库数量', lambda i: ch('xq', i), NUM, True),
            ('J', '出库成本', lambda i: f'{ch("xq", i)}*{ch("avg", i)}', MONEY, True),
            ('K', '月末数量', lambda i: ch('cq', i), NUM, True),
            ('L', '月末金额', lambda i: ch('cv', i), MONEY, True),
            ('M', '本月单价', lambda i: ch('avg', i), MONEY, False)]
    for L in locs:
        cols.append((CL(13 + L), f'=INDEX(lsm_loc,{L})&"（月末）"', (lambda LL: lambda i: loc_q(i, LL))(L), NUM, True))
    cols.append((CL(14 + NLOC), '安全库存', lambda i: f'IF(INDEX(spm_safe,{i})=0,"",INDEX(spm_safe,{i}))', NUM, False))
    x = 4
    nm('jxc_c', f"'{JXC}'!$BB${x + 2}:$BB${x + 1 + n}")
    for k in range(n):
        xx = x + 2 + k
        helper(ws, xx, 'BA', f'=IF(INDEX(chd_act,{k * N_MON + 1})=1,1,0)', INT)
        helper(ws, xx, 'BB', f'=BA{xx}' if k == 0 else f'=BB{xx - 1}+BA{xx}', INT)
    first, last = table(ws, x, cols, n, 'jxc_c', hc)
    for c_ in ('BA', 'BB'):
        ws.column_dimensions[c_].hidden = True
    kc, sc = 'K', CL(14 + NLOC)
    cf_bad(ws, f'{kc}{first}:{kc}{last}', f'AND(ISNUMBER({kc}{first}),{kc}{first}<-0.0001)')
    cf_remind(ws, f'{kc}{first}:{kc}{last}', f'AND(ISNUMBER({kc}{first}),ISNUMBER({sc}{first}),{kc}{first}<{sc}{first})')
    widths(ws, {'A': 10, 'B': 18, 'C': 12, 'D': 6})
    for k in range(5, 15 + NLOC):
        ws.column_dimensions[CL(k)].width = 12
    ROWS['jxc'] = dict(first=first, last=last)
    landscape(ws)


# ===================================================================== 销售分析
def build_xsfx(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    top(ws, '销售分析', 'P', '① 每个收入项目每个月的销售额、成本、毛利；② 每个商品类别本月和本年卖了多少、毛利多少。'
                          + ('按首页选的公司。' if MULTI else ''), 28)
    x = 4
    section(ws, x, '① 收入项目（销售渠道）', 'A')
    x += 1
    head(ws, x, 'A', '收入项目')
    head(ws, x, 'B', '项目')
    head(ws, x, 'C', '本年合计')
    mon_hdr(ws, x, 4)
    x += 1
    rows = {'ch0': x}
    for k in range(1, NCH + 1):
        for j, (lab, key) in enumerate((('销售额', f'rev{k}'), ('成本', f'cogs{k}'), ('毛利', None))):
            xx = x + (k - 1) * 3 + j
            if j == 0:
                auto(ws, xx, 'A', f'=INDEX(lsm_ch,{k})&""')
            auto(ws, xx, 'B', f'=IF(INDEX(lsm_ch,{k})="","","{lab}")')
            for i in range(1, 13):
                c_ = CL(3 + i)
                if key:
                    auto(ws, xx, c_, f'=IF(OR(INDEX(lsm_ch,{k})="",选月<{i}),"",{ydm(key, ym(i))})', MONEY)
                else:
                    auto(ws, xx, c_, f'=IF(OR(INDEX(lsm_ch,{k})="",选月<{i}),"",N({c_}{xx - 2})-N({c_}{xx - 1}))', MONEY)
            auto(ws, xx, 'C', f'=IF(INDEX(lsm_ch,{k})="","",SUM(D{xx}:O{xx}))', MONEY)
    x += NCH * 3 + 1
    section(ws, x, '② 商品类别', 'A')
    x += 1
    heads(ws, x, 'A', ['商品类别', '本月数量', '本月销售额', '本月成本', '本月毛利', '毛利率', '本年数量', '本年销售额', '本年成本', '本年毛利',
                       '毛利率'])
    x += 1
    rows['cat0'] = x
    cond = ',xsm_bci,公司条件' if MULTI else ''
    for k in range(1, N_LST + 1):
        xx = x + k - 1
        auto(ws, xx, 'A', f'=INDEX(lsm_icat,{k})&""')
        for per, cols_ in (('xsm_mi,本月序', 'BCDEF'), ('xsm_mi,">="&年起序,xsm_mi,"<="&末序', 'GHIJK')):
            q_, s_, c_, gp, pc = cols_
            z = lambda body: f'=IF(INDEX(lsm_icat,{k})="","",{body})'
            auto(ws, xx, q_, z(f'SUMIFS(xsm_sq,xsm_xcat,{k},{per}{cond})'), NUM)
            auto(ws, xx, s_, z(f'SUMIFS(xsm_sa,xsm_xcat,{k},{per}{cond})'), MONEY)
            auto(ws, xx, c_, z(f'SUMIFS(xsm_cost,xsm_xcat,{k},{per}{cond})'), MONEY)
            auto(ws, xx, gp, z(f'N({s_}{xx})-N({c_}{xx})'), MONEY)
            auto(ws, xx, pc, f'=IF(N({s_}{xx})=0,"",N({gp}{xx})/N({s_}{xx}))', RATE)
    xx = x + N_LST
    auto(ws, xx, 'A', '没分类的商品')
    for per, cols_ in (('xsm_mi,本月序', 'BCDEF'), ('xsm_mi,">="&年起序,xsm_mi,"<="&末序', 'GHIJK')):
        q_, s_, c_, gp, pc = cols_
        auto(ws, xx, q_, f'=SUMIFS(xsm_sq,xsm_xcat,0,xsm_ikm,">0",{per}{cond})', NUM)
        auto(ws, xx, s_, f'=SUMIFS(xsm_sa,xsm_xcat,0,xsm_ikm,">0",{per}{cond})', MONEY)
        auto(ws, xx, c_, f'=SUMIFS(xsm_cost,xsm_xcat,0,xsm_ikm,">0",{per}{cond})', MONEY)
        auto(ws, xx, gp, f'=N({s_}{xx})-N({c_}{xx})', MONEY)
        auto(ws, xx, pc, f'=IF(N({s_}{xx})=0,"",N({gp}{xx})/N({s_}{xx}))', RATE)
    rows['cat1'] = xx
    widths(ws, {'A': max(14, CH_W), 'B': 12, 'C': 14})
    for k in range(4, 16):
        ws.column_dimensions[CL(k)].width = 12
    ROWS['xsfx'] = rows
    landscape(ws)
