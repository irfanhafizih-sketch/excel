"""首页, 利润分析表 (营业利润表), 资产负债表 (资金状况) and the hidden 往来底稿 of the A089 report book (第四版)."""
from rbase89 import *
from ledger89b import XS_ERR, XS_WARN, GJ_ERR, GJ_WARN, ZJ_ERR, ZJ_WARN
from ledger89c import PL_LINES

PL_ROW0 = 5
PL_KEYS = [k for _l, k, _t in PL_LINES]
PL_ROW = {k: PL_ROW0 + i for i, k in enumerate(PL_KEYS)}
L_ZK = cap(120, 45)            # 资产负债表 lines per side
N_SUP = cap(300, 30)           # suppliers (采购录入, by first appearance) in 往来底稿


def build(sh, r):
    build_pl(sh[PLS])
    build_wd(sh[WD])
    build_zk(sh[ZK])
    build_home(sh[HOME])


# ===================================================================================== 利润分析表
def build_pl(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '营业利润表', 'R')
    ws['A2'] = '="编制单位："&报_公司'
    ws['A2'].font = F_TOTAL
    ws['D3'] = '=选年&"年"&选月&"月"'
    ws['D3'].font = F_TOTAL
    ws['E3'] = '单位：元'
    heads_at(ws, 4, [('A', '项目'), ('B', '行次'), ('C', '本年度期初\n（本月以前）'), ('D', '本月金额'), ('E', '本年累计金额')]
             + [(CL(5 + m), f'{m}月') for m in range(1, 13)] + [('R', '说明')], height=34)
    for i, (label, k, kind) in enumerate(PL_LINES):
        rr = PL_ROW[k]
        bold = kind is not None
        c = plain(ws, rr, 'A', label)
        if bold:
            c.font = F_TOTAL
        plain(ws, rr, 'B', i + 1)
        mcell(ws, rr, 'D', f'=IF(AND(选k>=1,选k<={NM}),INDEX(md_{k},选k),0)', bold=bold)
        mcell(ws, rr, 'E', f'=SUMIFS(md_{k},md_y,选年,md_k,"<="&选k)', bold=bold)
        mcell(ws, rr, 'C', f'=E{rr}-D{rr}', bold=bold)
        for m in range(1, 13):
            km = f'(选年*12+{m}-报_开账mi+1)'
            mcell(ws, rr, CL(5 + m), f'=IF(AND({km}>=1,{km}<=MIN({NM},MAX(选k,报_lastk))),INDEX(md_{k},{km}),"")', bold=bold)
    notes = {'sales': '销售录入的金额（供货价×数量）－往来调整的客户折让',
             'rebate': '资金录入“其他收入”类选营业返利的＋往来调整的厂家返利',
             'oinc': '“收费用”“其他收入”类的收入（利润表项目空着的都算这里）',
             'mat': '商品每月一次加权平均进价×数量（厂家直发按进货价）',
             'dist': '商业费用（有费用单按费用单，没有按商业登记测算）＋配送类费用＋商业费用调整',
             'rpt': '业务员的实发高开（高开扣 3.5点、16.5点、快递分担）＋底价结算业务员自留的高开＋直营红包＋返点类费用±业务员扣款补发',
             'e1': '后勤工资（实发）＋薪酬类费用', 'e14': '坏账核销＋坏账类费用'}
    for k, t in notes.items():
        ws.cell(PL_ROW[k], 18, t).font = F_NOTE
    r_end = PL_ROW['profit']
    ws.cell(r_end + 2, 1, '开账以前的月份没有数（这套帐从【基础资料】的开账日期开始记）。首页选年份、月份；1～12 月显示到最后一笔记录的月份。').font = F_NOTE
    widths(ws, {'A': 30, 'B': 6, 'C': 15, 'D': 15, 'E': 15, 'R': 60})
    for m in range(1, 13):
        ws.column_dimensions[CL(5 + m)].width = 14
    ws.freeze_panes = 'C5'
    page(ws, True, area=f"'{PLS}'!$A$1:$R${r_end}")


# ===================================================================================== 往来底稿 (balances at the 资产负债表 date)
def build_wd(ws):
    ws.sheet_state = 'hidden'
    X, K = '表末日', '表k'
    hidden_names(ws, [('表k', f'=MAX(0,MIN(选k,{NM}))', '0'),
                      ('表末日', f'=IF(选k<1,报_开账日-1,IF(选k>{NM},EOMONTH(报_开账日,{NM - 1}),月末日))', DATE)], 'A', 'B')
    c0 = [4]

    def lst(prefix, keys, n, rowfn, text_keys=()):
        C = table(ws, prefix, keys, n, rowfn, text_keys=text_keys, c0=c0[0])
        c0[0] += len(keys) + 1
        return C

    def cum(c, key, i, rr, flag):
        return f'={c(flag)}' if i == 1 else f'={c(key).replace(str(rr), str(rr - 1))}+{c(flag)}'

    nkx = lambda x: f'SUBSTITUTE(SUBSTITUTE(TRIM({x}),"（","("),"）",")")'
    by = lambda col_, key: f'{col_},{esc(key)}'
    le = lambda d: f'"<="&{d}'

    def wa(i, rr, c):
        return {'name': f'=INDEX(ac_name,{i})&""',
                'bal': (f'=IF({c("name")}="",0,ROUND(INDEX(ac_open,{i})+SUMIFS(zm_v,zm_acc,{i},zm_du,{le(X)})'
                        f'-SUMIFS(zm_v,zm_pev,{i},zm_du,{le(X)}),2))'),
                'sh': f'=IF({c("name")}<>"",1,0)', 'cs': cum(c, 'cs', i, rr, 'sh')}
    lst('wa', ['name', 'bal', 'sh', 'cs'], N_ACC, wa, ('name',))

    def wb(i, rr, c):
        nk = c('nk')
        f = {'name': f'=IF(INDEX(sy_first,{i})=1,INDEX(sy_name,{i})&"","")', 'nk': f'={nkx(c("name"))}',
             'ar': f'=IF({c("name")}="",0,ROUND(SUMIFS(xm_ar,xm_open,1,xm_brow,{i},xm_du,{le(X)}),2))',
             'zf': f'=IF({c("name")}="",0,ROUND(SUMIFS(xm_apz,xm_open,1,xm_brow,{i},xm_du,{le(X)}),2))',
             'fee': (f'=IF({c("name")}="",0,ROUND(SUMIFS(qy_amt,qy_it,{QI["应付商业费用"]},{by("qy_obj", nk)})'
                     f'+SUMIFS(sd_fee,sd_b,{i},sd_k,{le(K)})+SUMIFS(tm_v,tm_tt,{TT["商业费用调整"]},{by("tm_nob", nk)},tm_du,{le(X)})'
                     f'+SUMIFS(zm_v,zm_typ,{CT["付商业费用"]},{by("zm_nob", nk)},zm_du,{le(X)}),2))')}
        for a in ('ar', 'zf', 'fee'):
            f['s' + a] = f'=IF(ABS({c(a)})>0.005,1,0)'
            f['c' + a] = cum(c, 'c' + a, i, rr, 's' + a)
        return f
    lst('wb', ['name', 'nk', 'ar', 'zf', 'fee', 'sar', 'szf', 'sfee', 'car', 'czf', 'cfee'], N_SY, wb, ('name', 'nk'))

    def wr(i, rr, c):
        nk = c('nk')
        f = {'name': f'=IF(INDEX(ry_first,{i})=1,INDEX(ry_name,{i})&"","")', 'nk': f'={nkx(c("name"))}',
             'gk': (f'=IF({c("name")}="",0,ROUND(SUMIFS(qy_amt,qy_it,{QI["应付高开返点"]},{by("qy_obj", nk)})'
                    f'+SUMIFS(xm_fan,xm_prw,{i},xm_du,{le(X)})-SUMIFS(tm_v,tm_tt,{TT["业务员扣款"]},{by("tm_nob", nk)},tm_du,{le(X)})'
                    f'+SUMIFS(tm_v,tm_tt,{TT["业务员补发"]},{by("tm_nob", nk)},tm_du,{le(X)})'
                    f'+SUMIFS(zm_v,zm_typ,{CT["高开返点"]},{by("zm_nob", nk)},zm_du,{le(X)}),2))')}
        f['sgk'] = f'=IF(ABS({c("gk")})>0.005,1,0)'
        f['cgk'] = cum(c, 'cgk', i, rr, 'sgk')
        return f
    lst('wr', ['name', 'nk', 'gk', 'sgk', 'cgk'], N_RY, wr, ('name', 'nk'))

    def wg(i, rr, c):
        f = {'name': f'=IFERROR(INDEX(gm_skf,MATCH({i},gm_sc,0))&"","")',
             'ap': f'=IF({c("name")}="",0,ROUND(SUMIFS(gm_net,gm_open,1,gm_sid,{i},gm_du,{le(X)}),2))'}
        f['sap'] = f'=IF(ABS({c("ap")})>0.005,1,0)'
        f['cap'] = cum(c, 'cap', i, rr, 'sap')
        return f
    lst('wg', ['name', 'ap', 'sap', 'cap'], N_SUP, wg, ('name',))


# ---------------------------------------------------------------- the totals of the 资产负债表 (names zk_*)
def zk_totals():
    X, K = '表末日', '表k'
    le = lambda col_, d=X: f'{col_},"<="&{d}'
    q = lambda it, cl=None: f'SUMIFS(qy_amt,qy_it,{QI[it]}' + ('' if cl is None else f',qy_cl,{cl}') + ')'
    zt = lambda typ: f'SUMIFS(zm_v,zm_typ,{CT[typ]},{le("zm_du")})'
    tt = lambda typ: f'SUMIFS(tm_v,tm_tt,{TT[typ]},{le("tm_du")})'
    T = {
        'acc': 'SUM(wa_bal)',
        'kd': f'报_开账前待转+SUMIFS(xm_arf,{le("xm_du")})-SUMIFS(zm_kdm,{le("zm_du")})',
        'arr': f'SUMIFS(xm_ar,xm_open,1,{le("xm_du")})', 'arq': q('应收账款', 0),
        'stock': (f'报_期初库存+SUMIFS(gm_snet,gm_ik,">=1",{le("gm_ik", K)})-SUMIFS(xm_cost,xm_skm,">0",{le("xm_du")})'
                  f'+{q("库存商品（无数量）")}'),
        'transit': (f'SUMIFS(gm_net,{le("gm_du")})-SUMIFS(gm_snet,gm_ok,1,{le("gm_ik", K)})'
                    f'+SUMIFS(gm_snet,gm_pre,1,gm_ik,">"&{K})'),
        'preq': q('预付货款', 0),
        'depr': f'{q("应收保证金")}-{zt("上游保证金")}',
        'oth': f'{q("其他应收")}-{q("其他应付")}-{zt("往来款")}',
        'chkar': (f'SUMIFS(xm_arc,{le("xm_du")})+{q("应收账款", 1)}-SUMIFS(zm_rcv,{le("zm_du")})-{tt("客户折让")}'
                  f'-{tt("坏账核销")}'),
        'chkap': (f'SUMIFS(gm_apc,{le("gm_du")})+SUMIFS(xm_apz,xm_open,0,{le("xm_du")})+{q("应付货款", 1)}-{q("预付货款", 1)}'
                  f'+{zt("付货款")}-{tt("厂家返利")}'),
        'z99': f'SUMIFS(zm_v,zm_typ,99,{le("zm_du")})',
        'apr': f'SUMIFS(gm_net,gm_open,1,{le("gm_du")})', 'apz': f'SUMIFS(xm_apz,xm_open,1,{le("xm_du")})',
        'apq': q('应付货款', 0),
        'gk': (f'{q("应付高开返点")}+SUMIFS(xm_fan,{le("xm_du")})-{tt("业务员扣款")}+{tt("业务员补发")}+{zt("高开返点")}'),
        'fee': f'{q("应付商业费用")}+SUMIFS(sd_fee,{le("sd_k", K)})+{tt("商业费用调整")}+{zt("付商业费用")}',
        'wage': f'{q("应付工资")}+SUMIFS(wm_v,{le("wm_k", K)})+{zt("发工资")}',
        'hb': f'{q("应返红包")}+SUMIFS(hm_v,{le("hm_k", K)})+{zt("付返利红包")}',
        'depp': f'{q("应付保证金")}+{zt("下游保证金")}',
        'loan': f'{q("借款")}+{zt("借款")}',
        # 核对
        'e0': ('SUM(ac_open)+报_期初库存+报_开账前待转+SUMIFS(gm_snet,gm_pre,1)'
               + ''.join(f'+{q(it)}' for it in ('应收账款', '预付货款', '应收保证金', '其他应收', '库存商品（无数量）'))
               + ''.join(f'-{q(it)}' for it in ('应付货款', '应付保证金', '其他应付', '借款', '应付商业费用', '应付高开返点',
                                                '应付工资', '应返红包'))),
        'pft': f'SUMIFS(md_profit,{le("md_k", K)})',
        'eq': zt('股东往来'),
        # 货款核对 pieces
        'arcl': f'SUMIFS(xm_arc,{le("xm_du")})+{q("应收账款", 1)}', 'rcv': f'SUMIFS(zm_rcv,{le("zm_du")})',
        'dis': f'{tt("客户折让")}+{tt("坏账核销")}',
        'apcl': f'SUMIFS(gm_apc,{le("gm_du")})+SUMIFS(xm_apz,xm_open,0,{le("xm_du")})+{q("应付货款", 1)}-{q("预付货款", 1)}',
        'pay': f'-{zt("付货款")}', 'reb': tt('厂家返利'),
        'arf': f'SUMIFS(xm_arf,{le("xm_du")})', 'kdm': f'SUMIFS(zm_kdm,{le("zm_du")})',
    }
    return T


# ===================================================================================== 资产负债表
def build_zk(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '="资产负债表（资金状况，截至"&TEXT(表末日,"yyyy年m月d日")&"）"', 'E')
    note(ws, '首页选的月份的月末（开账以前的月份＝开账那天）。资金－负债＝资产金额（正为资，负为债）。应收、应付按核销状态（标“已付清”的不算）；'
             '库存＝期初库存＋入库－出库成本（每月一次加权平均进价）；在途＝采购录入发货了、入库日期还没到的。“待查”是核销状态跟资金录入的钱对不上的'
             '（看最下面的货款核对）。最下面核对：资产金额＝开账那天的资产金额＋开账以来的利润＋股东往来，差额应该是 0。', 'E', height=48)
    heads_at(ws, 4, [('A', '类别'), ('B', '项目'), ('C', '明细'), ('D', '金额'), ('E', '备注')])
    T = zk_totals()
    hidden_names(ws, [(f'zk_{k}', f'=ROUND({f},2)', MONEYF) for k, f in T.items()], 'H', 'I', row0=5)
    ws.column_dimensions['H'].hidden = True
    ws.column_dimensions['I'].hidden = True

    def one(label, v, e='""', pos=None):
        """a single line: pos None = signed, 'pos' = only when > 0, 'neg' = minus the value, only when < 0"""
        val = {None: v, 'pos': f'MAX(0,{v})', 'neg': f'MAX(0,-{v})'}[pos]
        return dict(label=label, n=f'IF(ABS({val})>0.005,1,0)', c=lambda k: '""', d=lambda k, val=val: val, e=lambda k: e)

    def lst(label, prefix, amt, csum, rest=None, rest_label=''):
        mx = f'MAX({prefix}_{csum})'
        n = mx if rest is None else f'{mx}+IF(ABS({rest})>0.005,1,0)'
        ix = lambda k: f'MATCH({k},{prefix}_{csum},0)'
        if rest is None:
            c = lambda k: f'INDEX({prefix}_name,{ix(k)})'
            d = lambda k: f'INDEX({prefix}_{amt},{ix(k)})'
        else:
            c = lambda k: f'IF({k}>{mx},"{rest_label}",INDEX({prefix}_name,{ix(k)}))'
            d = lambda k: f'IF({k}>{mx},{rest},INDEX({prefix}_{amt},{ix(k)}))'
        return dict(label=label, n=n, c=c, d=d, e=lambda k: '""')

    assets = [
        lst('货币资金（账户余额）', 'wa', 'bal', 'cs'),
        one('快递代收还没转回', 'zk_kd', '"京东等快递代收、已结清的货款，还没转回账户的"'),
        lst('应收账款（没付清的销售）', 'wb', 'ar', 'car', 'zk_arq', '期初（没核销的）'),
        one('库存商品', 'zk_stock', '"每月一次加权平均进价"'),
        one('在途（发货了还没入库）', 'zk_transit'),
        one('预付货款（期初，没核销的）', 'zk_preq'),
        one('应收保证金', 'zk_depr'),
        one('其他应收（往来款）', 'zk_oth', pos='pos'),
        one('已核销还没收到钱的货款（待查）', 'zk_chkar', '"见下面货款核对"', pos='pos'),
        one('付了钱还没核销的货款（待查）', 'zk_chkap', '"见下面货款核对"', pos='neg'),
        one('资金录入没分类的支出（待查）', 'zk_z99', '"资金录入没选收支类别、类别不对的钱"', pos='neg'),
    ]
    liabs = [
        lst('应付货款（采购，没付清的）', 'wg', 'ap', 'cap'),
        lst('应付货款（厂家直发，没付清的）', 'wb', 'zf', 'czf'),
        one('应付货款（期初，没核销的）', 'zk_apq'),
        lst('应付高开返点（业务员）', 'wr', 'gk', 'cgk', 'zk_gk-SUM(wr_gk)', '（没填对象的发放、事业部等）'),
        lst('应付商业费用', 'wb', 'fee', 'cfee', 'zk_fee-SUM(wb_fee)', '（没填对象的付款）'),
        one('应付工资', 'zk_wage'),
        one('应返红包', 'zk_hb'),
        one('应付保证金', 'zk_depp'),
        one('借款', 'zk_loan'),
        one('其他应付（往来款）', 'zk_oth', pos='neg'),
        one('收了钱还没核销的货款（待查）', 'zk_chkar', '"见下面货款核对"', pos='neg'),
        one('已核销还没付钱的货款（待查）', 'zk_chkap', '"见下面货款核对"', pos='pos'),
        one('资金录入没分类的收入（待查）', 'zk_z99', '"资金录入没选收支类别、类别不对的钱"', pos='pos'),
    ]

    def side(r0, secs, total_label, cat):
        for j, s in enumerate(secs):
            helper(ws, r0 + j, 'K', f'={"0" if j == 0 else f"$K${r0 + j - 1}"}+({s["n"]})', '0')
        endv = f'$K${r0}:$K${r0 + len(secs) - 1}'
        last = f'$K${r0 + len(secs) - 1}'
        for t in range(1, L_ZK + 1):
            rr = r0 + t - 1
            si, ki = f'$L{rr}', f'$M{rr}'
            helper(ws, rr, 'L', f'=IF({t}>{last},0,1+COUNTIF({endv},"<"&{t}))', '0')
            helper(ws, rr, 'M', f'=IF({si}=0,0,{t}-IF({si}=1,0,INDEX({endv},MAX(1,{si}-1))))', '0')
            ch = lambda parts: f'IF({si}=0,"",CHOOSE({si},{",".join(parts)}))'
            more = f'"（还有"&({last}-{L_ZK}+1)&"项没列出来，合计照算）"'
            ov = (lambda body, msg='""': f'=IF({last}>{L_ZK},{msg},{body})') if t == L_ZK else (lambda body, msg='': f'={body}')
            auto(ws, rr, 'A', ov(f'IF({t}=1,"{cat}","")'))
            auto(ws, rr, 'B', ov(ch([f'IF({ki}=1,"{s["label"]}","")' for s in secs]), more))
            auto(ws, rr, 'C', ov(ch([s['c'](ki) for s in secs])))
            mcell(ws, rr, 'D', ov(ch([s['d'](ki) for s in secs])))
            auto(ws, rr, 'E', ov(ch([s['e'](ki) for s in secs])))
        r_t = r0 + L_ZK
        total(ws, r_t, 'A', total_label)
        for c_ in 'BCE':
            total(ws, r_t, c_, None)
        total(ws, r_t, 'D', f'=ROUND(SUM(D{r0}:D{r_t - 1}),2)', MONEYF)
        lined(ws, f'A{r0}:E{r_t - 1}', f'$B{r0}&$C{r0}&$D{r0}<>""')
        return r_t

    for c_ in 'KLM':
        ws.column_dimensions[c_].hidden = True
    r_a = side(10, assets, '资金合计', '资金')
    r_l = side(r_a + 2, liabs, '负债合计', '负债')
    r_na = r_l + 1
    total(ws, r_na, 'A', '资产金额')
    total(ws, r_na, 'B', '资金－负债')
    total(ws, r_na, 'C', '正为资，负为债')
    total(ws, r_na, 'D', f'=D{r_a}-D{r_l}', MONEYF)
    total(ws, r_na, 'E', None)
    # ---- 核对
    rc = r_na + 2
    section(ws, rc, '核对（差额应该是 0）')
    rows = [('开账那天的资产金额', '=zk_e0', '账户期初＋期初库存＋开账时在途＋期初余额（收的减欠的）'),
            ('开账以来的利润总额', '=zk_pft', '利润分析表开账以来每个月的利润总额加起来'),
            ('开账以来的股东往来（投入－提款）', '=zk_eq', '资金录入“股东往来”类'),
            ('应有的资产金额', f'=D{rc + 1}+D{rc + 2}+D{rc + 3}', None),
            ('差额（资产金额－应有的）', f'=ROUND(D{r_na}-D{rc + 4},2)', None)]
    for j, (lab, f, e) in enumerate(rows):
        plain(ws, rc + 1 + j, 'B', lab)
        mcell(ws, rc + 1 + j, 'D', f, bold=(j == 4))
        if e:
            ws.cell(rc + 1 + j, 5, e).font = F_NOTE
    nm('资金状况核对', f"'{ZK}'!$D${rc + 5}")
    # ---- 货款核对 (状态核销 against the money)
    rk = rc + 7
    section(ws, rk, '货款核对（核销状态跟资金录入的钱）')
    krows = [('已核销的销售（标“已付清”的应收）', '=zk_arcl', '不含快递代收的单子；含期初应收标已付清的'),
             ('收到的货款（资金录入收货款，不含快递转回）', '=zk_rcv', None),
             ('客户折让、坏账核销（往来调整）', '=zk_dis', None),
             ('收款差额（＋已核销还没收到钱，－收了钱还没核销）', f'=D{rk + 1}-D{rk + 2}-D{rk + 3}', None),
             ('已核销的采购和厂家直发（标“已付清”的应付）', '=zk_apcl', '含期初应付标已付清的（减期初预付标已付清的）'),
             ('付出的货款（资金录入付货款）', '=zk_pay', None),
             ('厂家返利（往来调整，冲应付）', '=zk_reb', None),
             ('付款差额（＋已核销还没付钱，－付了钱还没核销）', f'=D{rk + 5}-D{rk + 6}-D{rk + 7}', None),
             ('开账前快递待转款（基础资料）', '=报_开账前待转', None),
             ('快递代收、已结清的销售', '=zk_arf', '结算方式“回款走快递代收”的单子标已付清的'),
             ('快递转回账户的钱（资金录入）', '=zk_kdm', '收支类别“快递代收回款”，或者收货款的摘要有关键词的'),
             ('快递还没转回', f'=D{rk + 9}+D{rk + 10}-D{rk + 11}', None)]
    for j, (lab, f, e) in enumerate(krows):
        plain(ws, rk + 1 + j, 'B', lab)
        mcell(ws, rk + 1 + j, 'D', f, bold=(j in (3, 7, 11)))
        if e:
            ws.cell(rk + 1 + j, 5, e).font = F_NOTE
    r_end = rk + len(krows)
    # summary on top
    for j, (lab, b_, c_txt, ref) in enumerate((('资金合计', '（明细见下面）', None, f'D{r_a}'), ('负债合计', '（明细见下面）', None, f'D{r_l}'),
                                                ('资产金额', '资金－负债', '正为资，负为债', f'D{r_na}'),
                                                ('核对', '差额应该是 0（见下面）', None, f'D{rc + 5}'))):
        rr = 5 + j
        total(ws, rr, 'A', lab)
        total(ws, rr, 'B', b_)
        total(ws, rr, 'C', c_txt)
        total(ws, rr, 'D', f'={ref}', MONEYF)
        total(ws, rr, 'E', None)
    nm('资金合计', f"'{ZK}'!$D${r_a}")
    nm('负债合计', f"'{ZK}'!$D${r_l}")
    nm('资产金额', f"'{ZK}'!$D${r_na}")
    ROWS['zk'] = dict(r_a=r_a, r_l=r_l, r_na=r_na, rc=rc, rk=rk)
    widths(ws, {'A': 10, 'B': 34, 'C': 32, 'D': 17, 'E': 40})
    ws.freeze_panes = 'A9'
    page(ws, False, area=f"'{ZK}'!$A$1:$E${r_end}")


# ===================================================================================== 首页
TOC = [(PLS, '营业利润表：本月、本年累计、1～12 月'),
       (ZK, '资产负债表（资金状况）：资金、负债、资产金额，核对和货款核对'),
       (CB, '产品利润分析：按大类、按单品、按事业部，毛利从高到低（含杯子）'),
       (KLR, '客户利润分析表：每个客户的毛利，从高到低'),
       (YWG, '业务员高开：高开返点、3.5点、16.5点、快递费、实发高开'),
       (YSH, '应收汇总：没付清的销售，按客户 1～12 月'),
       (YFH, '应付汇总：没付清的采购、厂家直发，按供应商 1～12 月'),
       (KXS, '客户销售：每个客户 1～12 月的销售额，从高到低'),
       (GJX, '供应商进货：每个供应商 1～12 月的进货额，从高到低'),
       (RSM, '使用说明：两本怎么用、预留行数、取数上限、怎么加行'),
       (SJJ, '数据检查：录入本有问题的行（隐藏的表，首页数得到）')]
CHECKS = [('销售录入', 'xm'), ('采购录入', 'gm'), ('资金录入', 'zm'), ('往来调整', 'tm'), ('直营红包费用', 'hm'), ('后勤工资费用', 'wm')]


def build_home(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '=报_公司&" 财务报表（"&期间&"）"', 'H')
    note(ws, '黄格子可以选：年份、月份（空＝最后一笔记录的月份），起始日期、截止日期（利润期间选“区间”时用，空＝今年 1 月 1 日到选的月末），'
             '利润期间（产品利润、客户利润、业务员高开用：本月／本年／区间，空＝本月）。这本用外部链接读录入本：两个文件放在同一个文件夹，'
             '打开时选“更新链接”；没更新时用上次保存时存下的录入本的数。', 'H', height=46)
    selector(ws, 'B4', 'A4', '年份', '0')
    selector(ws, 'D4', 'C4', '月份', '0')
    selector(ws, 'F4', 'E4', '起始日期', DATE)
    selector(ws, 'H4', 'G4', '截止日期', DATE)
    selector(ws, 'B5', 'A5', '利润期间', lst='本月,本年,区间')
    plain(ws, 5, 'C', '现在看')
    ws.merge_cells('D5:F5')
    auto(ws, 5, 'D', '=期间')
    plain(ws, 5, 'G', '最后记录')
    auto(ws, 5, 'H', '=报_最后日', DATE)
    section(ws, 7, '本月和本年')
    heads_at(ws, 8, [('A', '项目'), ('B', '本月'), ('C', '本年累计')])
    for j, (lab, k) in enumerate([('营业收入', 'inc'), ('营业成本', 'cost'), ('营业费用', 'exp'), ('利润总额', 'profit')]):
        rr = 9 + j
        plain(ws, rr, 'A', lab)
        mcell(ws, rr, 'B', f"='{PLS}'!D{PL_ROW[k]}", bold=(k == 'profit'))
        mcell(ws, rr, 'C', f"='{PLS}'!E{PL_ROW[k]}", bold=(k == 'profit'))
    section(ws, 7, '月末', 'E')
    heads_at(ws, 8, [('E', '项目'), ('F', '金额')])
    for j, (lab, f) in enumerate([('资金合计', '=资金合计'), ('负债合计', '=负债合计'), ('资产金额', '=资产金额'),
                                  ('资产负债表核对（应该是 0）', '=资金状况核对')]):
        rr = 9 + j
        plain(ws, rr, 'E', lab)
        mcell(ws, rr, 'F', f, bold=(j == 3))
    cf_bad(ws, 'F12', 'ABS($F$12)>0.005')
    section(ws, 14, '录入检查（详细见【数据检查】）')
    heads_at(ws, 15, [('A', '录入本的表'), ('B', '红字（这一行不算）'), ('C', '注意（算了，看一下）'), ('D', '报表取数')])
    for j, (sheet, p) in enumerate(CHECKS):
        rr = 16 + j
        plain(ws, rr, 'A', sheet)
        if p in ('xm', 'gm', 'zm', 'tm'):
            auto(ws, rr, 'B', f'=COUNTIFS({p}_pc,">0",{p}_pc,"<100")', CNT)
            auto(ws, rr, 'C', f'=COUNTIF({p}_pc,">=100")', CNT)
        else:
            auto(ws, rr, 'B', None)
            auto(ws, rr, 'C', None)
        lastx = f'(IFERROR(LOOKUP(2,1/({p}_has=1),ROW({p}_has)),1)-1)'      # the last mirror row with data (1 = the first entry row)
        capx = f'(ROWS({p}_has)-1)'                  # rows the mirror reads (its names end at the ▲ row; made longer = more)
        auto(ws, rr, 'D', (f'=IF(N({p}_over)=1,"超出取数上限（见使用说明）",IF({lastx}>INT({capx}*0.9),'
                           f'"快满了：读到第 "&{lastx}&" 行，最多 "&{capx}&" 行",""))'))
        cf_bad(ws, f'B{rr}', f'N($B${rr})>0')
        cf_remind(ws, f'C{rr}', f'N($C${rr})>0')
        cf_bad(ws, f'D{rr}', f'$D${rr}<>""')
    ROWS['home_check'] = 16
    section(ws, 14, '报表目录', 'E')
    for j, (sheet, text) in enumerate(TOC):
        link(ws, 15 + j, 'E', sheet, sheet)
        c = ws.cell(15 + j, 6, text.split('：', 1)[1])
        c.font = F_NOTE
        ws.merge_cells(f'F{15 + j}:H{15 + j}')
    widths(ws, {'A': 26, 'B': 18, 'C': 20, 'D': 26, 'E': 26, 'F': 22, 'G': 12, 'H': 26})
    page(ws, True, area=f"'{HOME}'!$A$1:$H${15 + len(TOC)}")
