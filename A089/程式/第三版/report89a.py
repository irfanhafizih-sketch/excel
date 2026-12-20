"""首页, 利润分析表, 资产负债表, 产品利润分析, 人员利润分析表, 客户利润分析表 of the A089 report book (第三版)."""
from rbase89 import *
import plitems89 as PI
from ledger89a import person_idx

PL_ROW0 = 5                                   # 利润分析表: first line row
PL_ROW = {k: PL_ROW0 + i for i, (k, _l, _t) in enumerate(PI.PL_LINES)}
L_ZK = 12 if SMALL else 80                    # 资产负债表 list rows per side
L_KL = 40 if SMALL else 500                   # 客户利润分析表 rows
L_YW = 40 if SMALL else 500                   # 人员利润分析表 ③ lines
SETTLE_TXT = 'IF({blk}=1,"期初",IF({js}>0,INDEX(js_name,{js}),"（客户付款）"))'


def build(sh, r):
    build_pl(sh[PLS])
    build_cb(sh[CB], sh[CD])
    build_zk(sh[ZK], sh[CD])
    build_rp(sh[YWC], sh[CD])
    build_kl(sh[KLR], sh[CD])
    build_home(sh[HOME])


def in_k(k):
    return f'AND({k}>=0,{k}<{NM})'


def cum(a, key, i, rr, flag):
    return f'={"0" if i == 1 else a(key).replace(str(rr), str(rr - 1))}+{a(flag)}'


def period_sel(ws, cell, label_cell, prefix, default_txt):
    """a 本月／本年／区间 selector: names {prefix}_mode (1 本月, 2 本年, 3 区间), {prefix}_lo, {prefix}_hi, {prefix}_txt"""
    selector(ws, cell, label_cell, '期间', lst='本月,本年,区间')
    ref = f"'{ws.title}'!${cell[0]}${cell[1:]}"
    d = {'本月': 1, '本年': 2, '区间': 3}[default_txt]
    return [(f'{prefix}_mode', f'=IF(TRIM({ref}&"")="本月",1,IF(TRIM({ref}&"")="本年",2,IF(TRIM({ref}&"")="区间",3,{d})))', '0'),
            (f'{prefix}_lo', f'=CHOOSE({prefix}_mode,月初前,年初点,区间前)', DATE),
            (f'{prefix}_hi', f'=CHOOSE({prefix}_mode,月末日,月末日,区间止)', DATE),
            (f'{prefix}_txt', f'=CHOOSE({prefix}_mode,期间,选年&"年1～"&选月&"月",区间)', None)]


# ===================================================================================== 利润分析表 (营业利润表)
def build_pl(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '营业利润表', 'R')
    ws['A2'] = '="编制单位："&公司名&"-"&选年'
    ws['A2'].font = F_TOTAL
    ws['D3'] = '=期间'
    ws['E3'] = '单位：元'
    heads_at(ws, 4, [('A', '项目'), ('B', '行次'), ('C', '本年度期初\n（本月以前）'), ('D', '本月金额'), ('E', '本年累计金额')]
             + [(CL(5 + m), f'{m}月') for m in range(1, 13)], height=34)
    head(ws, 4, 'R', '说明')
    leaves = {k for k, _l, t in PI.PL_LINES if t == 'leaf'}
    for i, (k, label, t) in enumerate(PI.PL_LINES):
        rr = PL_ROW[k]
        bold = t != 'leaf'
        c = plain(ws, rr, 'A', label if bold else '  ' + label)
        if bold:
            c.font = F_TOTAL
        plain(ws, rr, 'B', i + 1)
        if k in leaves:
            d = f'=IF({in_k("选k")},INDEX(md_{k},选k+1),0)'
            e = f'=SUMIFS(md_{k},md_y,选年,md_k,"<="&选k,md_k,">=0")'
            months = []
            for m in range(1, 13):
                km = f'(选年*12+{m}-报_开账mi)'
                months.append(f'=IF(AND({km}>=0,{km}<{NM},{km}<=选k),INDEX(md_{k},{km}+1),"")')
        else:
            kids = PI.GROUPS.get(k)
            if k == 'profit':
                f = lambda col_: (f'=IF({col_}{PL_ROW["rev"]}&{col_}{PL_ROW["cost"]}&{col_}{PL_ROW["exp"]}="","",'
                                  f'N({col_}{PL_ROW["rev"]})-N({col_}{PL_ROW["cost"]})-N({col_}{PL_ROW["exp"]}))')
            else:
                f = lambda col_, kids=kids: (f'=IF(COUNT({",".join(f"{col_}{PL_ROW[x]}" for x in kids)})=0,"",'
                                             f'SUM({",".join(f"{col_}{PL_ROW[x]}" for x in kids)}))')
            d, e = f('D'), f('E')
            months = [f(CL(5 + m)) for m in range(1, 13)]
        mcell(ws, rr, 'D', d, bold=bold)
        mcell(ws, rr, 'E', e, bold=bold)
        mcell(ws, rr, 'C', f'=E{rr}-D{rr}', bold=bold)
        for m in range(1, 13):
            mcell(ws, rr, CL(5 + m), months[m - 1], bold=bold)
    notes = {'sales': '销售金额（含税）－客户折让', 'mat': '加权平均进价×数量（厂家直发按进货价）',
             'dist': '商业费用（费用单或按商业登记测算）＋配送类费用－业务员承担的扣点和运费',
             'rpt': '业务员的高开（底价以上）＋直营红包＋返点类费用±业务员扣款补发', 'rebate': '厂家返利（营业返利类收入＋往来调整的厂家返利）',
             'e1': '后勤工资（实发）＋薪酬类费用', 'e14': '坏账核销＋坏账类费用'}
    for k, t in notes.items():
        c = ws.cell(PL_ROW[k], 18, t)
        c.font = F_NOTE
    r_end = PL_ROW['profit']
    ws.cell(r_end + 2, 1, '开账以前的月份没有数（这套帐从【基础资料】的开账日期开始记）。首页选年份、月份。').font = F_NOTE
    widths(ws, {'A': 30, 'B': 6, 'C': 15, 'D': 15, 'E': 15, 'R': 52})
    for m in range(1, 13):
        ws.column_dimensions[CL(5 + m)].width = 14
    ws.freeze_panes = 'C5'
    PRINT[PLS] = f"'{PLS}'!$A$1:$E${r_end}"


# ===================================================================================== 产品利润分析
def build_cb(ws, cd):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '=选年&"年"&选月&"月份 "&IF(成本期=1,"（本年累计）","")&"产品利润分析"', 'I')
    selector(ws, 'B3', 'A3', '本月／本年（空＝本月）', lst='本月,本年')
    hidden_names(ws, [('成本期', f"=IF(TRIM('{CB}'!$B$3&\"\")=\"本年\",1,0)", '0'),
                      ('成本lo', '=IF(成本期=1,年初点,月初前)', DATE), ('成本hi', '=月末日', DATE)], 'K', 'L')
    ws.column_dimensions['K'].hidden = True
    ws.column_dimensions['L'].hidden = True
    cols = ['B', 'C', 'D', 'E', 'F', 'G', 'H', 'I']
    names = ['成本金额', '底价金额', '销售金额', '高开返点', '公司配送费', '红包', '毛利', '毛利率']
    md = lambda k: f'IF(成本期=1,SUMIFS(md_{k},md_y,选年,md_k,"<="&选k,md_k,">=0"),IF({in_k("选k")},INDEX(md_{k},选k+1),0))'
    hbp = lambda p: f'SUMIFS(hb_amt,hb_p,{p},hb_ok,1,hb_mend,">"&成本lo,hb_mend,"<="&成本hi)'
    section(ws, 5, '单品（每个商品）')
    heads_at(ws, 6, [('A', '商品名称')] + list(zip(cols, names)))
    p_tot = 7
    total(ws, p_tot, 'A', '合计（＝利润分析表）')
    tot = {'B': md('mat'), 'C': md('dj'), 'D': md('sales'), 'E': f'{md("rpt")}-{md("hb")}', 'F': md('dist'), 'G': md('hb')}
    for c_, f in tot.items():
        total(ws, p_tot, c_, '=' + f, MONEYF)
    total(ws, p_tot, 'H', f'=D{p_tot}-B{p_tot}-E{p_tot}-F{p_tot}-G{p_tot}', MONEYF)
    total(ws, p_tot, 'I', f'=IF(D{p_tot}=0,"",H{p_tot}/D{p_tot})', PCTF)
    p_un = p_tot + 1
    plain(ws, p_un, 'A', '未分（客户折让、返点配送类费用、没分出去的商业费用、调整）', wrap=True)
    ws.row_dimensions[p_un].height = 30
    def cbrow(i, rr, c):
        a = c
        x = lambda col_: f'SUMIF(xd_cbq,{i},{col_})'          # xd_cbq = 商品 of the rows in the period (−1 outside)
        return {'act': (f'=IF(INDEX(sp_name,{i})="",0,IF(ABS({x("xd_amt")})+ABS({x("xd_cost")})+ABS({x("xd_djamt")})'
                        f'+ABS({hbp(i)})>=0.005,1,0))'),
                'cum': cum(a, 'cum', i, rr, 'act')}
    cd_table(cd, 'cbp', ['act', 'cum'], N_SP, cbrow)
    q0 = p_un + 1
    for k in range(1, N_SP + 1):
        rr = q0 + k - 1
        helper(ws, rr, 'K', f'=IFERROR(MATCH({k},cbp_cum,0),0)', '0')
        p = f'$K{rr}'
        g = lambda body: f'=IF({p}=0,"",{body})'
        x = lambda col_: f'SUMIF(xd_cbq,{p},{col_})'
        auto(ws, rr, 'A', f'=IF({p}=0,"",INDEX(sp_name,{p}))')
        mcell(ws, rr, 'B', g(x('xd_cost')))
        mcell(ws, rr, 'C', g(x('xd_djamt')))
        mcell(ws, rr, 'D', g(x('xd_amt')))
        mcell(ws, rr, 'E', g(x('xd_gkp')))
        mcell(ws, rr, 'F', g(f'{x("xd_fee")}-{x("xd_burp")}'))
        mcell(ws, rr, 'G', g(hbp(p)))
        mcell(ws, rr, 'H', f'=IF({p}=0,"",D{rr}-B{rr}-E{rr}-F{rr}-G{rr})')
        auto(ws, rr, 'I', f'=IF(OR({p}=0,N(D{rr})=0),"",H{rr}/D{rr})', PCTF)
    q1 = q0 + N_SP - 1
    for c_ in cols[:-1]:
        mcell(ws, p_un, c_, f'={c_}{p_tot}-SUM({c_}{q0}:{c_}{q1})')
    lined(ws, f'A{q0}:I{q1}', f'$A{q0}<>""')
    ws.merge_cells('A2:I2')
    c = ws.cell(2, 1, '毛利＝销售金额－成本金额－高开返点－公司配送费－红包；高开返点＝业务员的高开（底价以上，他拿的）；公司配送费＝分到的商业费用'
                      '－业务员承担的扣点和运费；红包＝直营红包费用登记的这个商品的。')
    c.font, c.alignment = F_NOTE, A_WRAP
    ws.row_dimensions[2].height = 32
    widths(ws, {'A': 44, 'B': 14, 'C': 14, 'D': 14, 'E': 14, 'F': 14, 'G': 12, 'H': 14, 'I': 9})
    ws.freeze_panes = 'B7'
    PRINT[CB] = f"'{CB}'!$A$1:$I${q1}"


# ===================================================================================== 资产负债表 (资金状况)
SECS = {  # section: (side, label)
    1: ('资金', '银行、现金、微信'), 2: ('资金', '应收保证金'), 3: ('资金', '其他应收（备用金、借支）'), 4: ('资金', '预付货款'),
    5: ('资金', '应收账款（销售款）'), 6: ('资金', '库存商品'), 7: ('资金', '在途商品（发货了还没入库）'), 8: ('资金', '待查（付出去没分清的）'),
    9: ('负债', '借款'), 10: ('负债', '应付保证金'), 11: ('负债', '应付账款（货款）'), 12: ('负债', '应付账款（商业费用）'),
    13: ('负债', '应付职工薪酬（后勤）'), 14: ('负债', '应付账款（高开返点）'), 15: ('负债', '应返晒单红包'), 16: ('负债', '预收账款（多付的货款）'),
    17: ('负债', '其他应付'), 18: ('负债', '待查（收进来没分清的）')}
ASSETS = [1, 2, 3, 4, 5, 6, 7, 8]
LIABS = [9, 10, 11, 12, 13, 14, 15, 16, 17, 18]


def build_zk(ws, cd):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '="资产负债表（资金状况，截至"&TEXT(月末日,"yyyy年m月d日")&"）"', 'E')
    note(ws, '首页选的月份的月末（开账以前的月份＝开账那天）。资金－负债＝资产金额（正为资，负为债）。应收账款按商业（还没回款的单子按出库的商业分）；库存＝每个商业的数量×那个月的加权平均进价；'
             '在途＝采购录入发货了、入库日期还没到的；应付高开返点按业务员的事业部（暂扣＝客户还没回款的那部分）。最下面核对：资产金额的变动＝开账以来的利润＋股东投入－提款，应该是 0。',
         'E', height=48)
    heads_at(ws, 4, [('A', '类别'), ('B', '项目'), ('C', '明细'), ('D', '金额'), ('E', '备注')])
    # ---- 查询底稿: section lists
    pflag = {  # section: condition on the party row (w(col) = that column of the row)
        2: lambda w: f'{w("due")}>0.005', 3: lambda w: f'{w("oe")}>0.005', 4: lambda w: f'AND({w("t")}=4,{w("te")}>0.005)',
        9: lambda w: f'{w("le")}>0.005', 10: lambda w: f'{w("dde")}>0.005', 11: lambda w: f'AND({w("t")}=4,{w("te")}<-0.005)',
        12: lambda w: f'AND({w("t")}=2,ABS({w("fe")})>0.005)', 13: lambda w: f'AND({w("t")}=3,ABS({w("w2e")})>0.005)',
        15: lambda w: f'AND({w("t")}=1,ABS({w("he")})>0.005)', 16: lambda w: f'AND({w("t")}<4,{w("te")}<-0.005)',
        17: lambda w: f'{w("oe")}<-0.005'}
    def zrow(i, rr, c):
        a = c
        w = lambda col_: f'INDEX(wd_{col_},{i})'
        f = {}
        for s, cond in pflag.items():
            f[f's{s}'] = f'=IF(AND(INDEX(wd_first,{i})=1,{cond(w)}),1,0)'
        for s in pflag:
            f[f'c{s}'] = cum(a, f'c{s}', i, rr, f's{s}')
        return f
    pk = [f's{s}' for s in pflag] + [f'c{s}' for s in pflag]
    cd_table(cd, 'zkp', pk, N_PARTY, zrow)
    def brow(i, rr, c):
        a = c
        tracked = f'OR(INDEX(sy_type,{i})={ST["过票商业"]},INDEX(sy_type,{i})={ST["自营"]})'
        f = {'name': f'=INDEX(sy_name,{i})&""',
             'ar': f'=IF({a("name")}="",0,ROUND(SUMIFS(xd_opene,xd_gbiz,{i}),2))',
             'inv': (f'=IF(OR({a("name")}="",NOT({tracked})),0,ROUND(SUMPRODUCT(kb_q{i},kb_avg)+INDEX(wd_inv0,{POFF[2] + i}),2))'),
             'trn': (f'=IF({a("name")}="",0,ROUND(SUMIFS(gd_net,gd_biz,{i},gd_trk,1,gd_pre,1)'
                     f'+SUMIFS(gd_net,gd_biz,{i},gd_trk,1,gd_pre,0,gd_d,"<="&月末日)'
                     f'-SUMIFS(gd_net,gd_biz,{i},gd_tr,1,gd_idu,"<="&月末日),2))')}
        for s, col_ in ((5, 'ar'), (6, 'inv'), (7, 'trn')):
            f[f's{s}'] = f'=IF(ABS({a(col_)})>0.005,1,0)'
        for s in (5, 6, 7):
            f[f'cs{s}'] = cum(a, f'cs{s}', i, rr, f's{s}')
        return f
    cd_table(cd, 'zkb', ['name', 'ar', 'inv', 'trn', 's5', 's6', 's7', 'cs5', 'cs6', 'cs7'], N_SY, brow, text_keys=('name',))
    ND = N_RY + 1                 # 事业部 (+ 没有事业部的)
    def drow(i, rr, c):
        a = c
        d = i if i < ND else 0
        f = {'name': f'=INDEX(dept_name,{i})&""' if i < ND else '="没有事业部的"',
             'amt': (f'=IF({a("name")}="",0,ROUND(SUMIFS(wd_w1e,wd_t,3,wd_dept,{d})+SUMIFS(qy_w1,qy_prow,0,qy_odept,{d}),2))'),
             'hold': f'=IF({a("name")}="",0,ROUND(SUMIFS(wd_hold,wd_t,3,wd_dept,{d}),2))'}
        f['s14'] = f'=IF(ABS({a("amt")})>0.005,1,0)'
        f['cs14'] = cum(a, 'cs14', i, rr, 's14')
        return f
    cd_table(cd, 'zkd', ['name', 'amt', 'hold', 's14', 'cs14'], ND, drow, text_keys=('name',))
    def arow(i, rr, c):
        a = c
        return {'s1': f'=IF(INDEX(ac_first,{i})=1,1,0)', 'cs1': cum(a, 'cs1', i, rr, 's1')}
    cd_table(cd, 'zka', ['s1', 'cs1'], N_ACC, arow)
    # ---- section totals (hidden H:I) and singles
    pend = 'SUMIFS(zd_pend,zd_d,"<="&月末日)'
    qo = 'SUMIFS(qy_o,qy_prow,0)'
    T = {
        1: 'SUMIFS(ac_be,ac_first,1)', 2: 'SUMIFS(wd_due,wd_due,">0")', 3: f'SUMIFS(wd_oe,wd_oe,">0")+MAX(0,{qo})',
        4: 'SUMIFS(wd_te,wd_t,4,wd_te,">0")', 5: 'SUMIFS(wd_te,wd_t,"<4",wd_te,">0")',
        6: ('SUMIFS(qk_amt,qk_ok,1)+SUMIFS(gd_net,gd_tr,1,gd_idu,"<="&月末日)-SUMIFS(xd_cost,xd_tr,1,xd_d,"<="&月末日)'
            '+SUM(wd_inv0)'),
        7: ('SUMIFS(gd_net,gd_trk,1,gd_pre,1)+SUMIFS(gd_net,gd_trk,1,gd_pre,0,gd_d,"<="&月末日)'
            '-SUMIFS(gd_net,gd_tr,1,gd_idu,"<="&月末日)'), 8: f'MAX(0,{pend})',
        9: 'SUM(wd_le)', 10: 'SUM(wd_dde)', 11: '-SUMIFS(wd_te,wd_t,4,wd_te,"<0")', 12: 'SUMIFS(wd_fe,wd_t,2)',
        13: 'SUMIFS(wd_w2e,wd_t,3)+SUMIFS(qy_w2,qy_prow,0)', 14: 'SUMIFS(wd_w1e,wd_t,3)+SUMIFS(qy_w1,qy_prow,0)',
        15: 'SUMIFS(wd_he,wd_t,1)+SUMIFS(qy_h,qy_prow,0)+SUMIFS(zd_hf,zd_prow,0,zd_d,"<="&月末日)',
        16: '-SUMIFS(wd_te,wd_t,"<4",wd_te,"<0")',
        17: f'-SUMIFS(wd_oe,wd_oe,"<0")+MAX(0,-{qo})', 18: f'MAX(0,-{pend})'}
    items = [(f'zk_T{s}', f'=ROUND({f},2)', MONEYF) for s, f in T.items()]
    # lines per section (singles: 1 line when not 0)
    cnt = {1: 'MAX(zka_cs1)', 2: 'MAX(zkp_c2)', 3: f'MAX(zkp_c3)+IF({qo}>0.005,1,0)', 4: 'MAX(zkp_c4)',
           5: 'MAX(zkb_cs5)+IF(ABS(zk_T5-SUM(zkb_ar))>0.005,1,0)', 6: 'MAX(zkb_cs6)+IF(ABS(zk_T6-SUM(zkb_inv))>0.005,1,0)',
           7: 'MAX(zkb_cs7)+IF(ABS(zk_T7-SUM(zkb_trn))>0.005,1,0)',
           9: 'MAX(zkp_c9)', 10: 'MAX(zkp_c10)', 11: 'MAX(zkp_c11)', 12: 'MAX(zkp_c12)',
           13: 'MAX(zkp_c13)+IF(ABS(SUMIFS(qy_w2,qy_prow,0))>0.005,1,0)', 14: 'MAX(zkd_cs14)',
           15: 'MAX(zkp_c15)+IF(ABS(zk_T15-SUMIFS(wd_he,wd_t,1))>0.005,1,0)', 16: 'MAX(zkp_c16)',
           17: f'MAX(zkp_c17)+IF({qo}<-0.005,1,0)'}
    for s in (8, 18):
        cnt[s] = f'IF(ABS(zk_T{s})>0.005,1,0)'
    items += [(f'zk_n{s}', f'={cnt[s]}', '0') for s in range(1, 19)]
    hidden_names(ws, items, 'H', 'I', row0=5)
    ws.column_dimensions['H'].hidden = True
    ws.column_dimensions['I'].hidden = True
    party_col = {2: 'wd_due', 3: 'wd_oe', 4: 'wd_te', 9: 'wd_le', 10: 'wd_dde', 11: 'wd_te', 12: 'wd_fe', 13: 'wd_w2e',
                 15: 'wd_he', 16: 'wd_te', 17: 'wd_oe'}
    party_neg = {11, 16, 17}
    no_obj = {3: (f'{qo}', '（没有对象的）'), 13: ('SUMIFS(qy_w2,qy_prow,0)', '（没有对象的）'),
              15: ('zk_T15-SUMIFS(wd_he,wd_t,1)', '（没有对象的）'), 17: (f'-{qo}', '（没有对象的）')}

    def side(r0, secs, total_label):
        ends = []
        for j, s in enumerate(secs):
            cell = f'$K${r0 + j}'
            helper(ws, r0 + j, 'K', f'={"0" if j == 0 else ends[-1]}+zk_n{s}', '0')
            ends.append(cell)
        ws.column_dimensions['K'].hidden = True
        endv = f'$K${r0}:$K${r0 + len(secs) - 1}'
        for t_ in range(1, L_ZK + 1):
            rr = r0 + t_ - 1
            s_i = f'$L{rr}'
            k_i = f'$M{rr}'
            helper(ws, rr, 'L', f'=IF({t_}>{ends[-1]},0,1+COUNTIF({endv},"<"&{t_}))', '0')
            helper(ws, rr, 'M', f'=IF({s_i}=0,0,{t_}-IF({s_i}=1,0,INDEX({endv},MAX(1,{s_i}-1))))', '0')
            nm_b, nm_c, nm_d, nm_e = [], [], [], []
            for s in secs:
                sec_label = SECS[s][1]
                if s == 1:
                    ix = f'IFERROR(MATCH({k_i},zka_cs1,0),1)'
                    c_, d_, e_ = f'INDEX(ac_name,{ix})', f'INDEX(ac_be,{ix})', '""'
                elif s in party_col:
                    ix = f'IFERROR(MATCH({k_i},zkp_c{s},0),1)'
                    c_ = f'INDEX(wd_name,{ix})'
                    d_ = f'{"-" if s in party_neg else ""}INDEX({party_col[s]},{ix})'
                    if s in no_obj:
                        v, lab = no_obj[s]
                        c_ = f'IF({k_i}>MAX(zkp_c{s}),"{lab}",{c_})'
                        d_ = f'IF({k_i}>MAX(zkp_c{s}),{v},{d_})'
                    e_ = '""'
                elif s in (5, 6, 7):
                    col = {5: 'zkb_ar', 6: 'zkb_inv', 7: 'zkb_trn'}[s]
                    ix = f'IFERROR(MATCH({k_i},zkb_cs{s},0),1)'
                    rest = f'zk_T{s}-SUM({col})'
                    lab = {5: '其他（期初余额、调整、多冲的）', 6: '（尾差、负库存的差额）', 7: '（入库日期超出报表范围的）'}[s]
                    c_ = f'IF({k_i}>MAX(zkb_cs{s}),"{lab}",INDEX(zkb_name,{ix}))'
                    d_ = f'IF({k_i}>MAX(zkb_cs{s}),{rest},INDEX({col},{ix}))'
                    e_ = '""'
                elif s == 14:
                    ix = f'IFERROR(MATCH({k_i},zkd_cs14,0),1)'
                    c_ = f'INDEX(zkd_name,{ix})'
                    d_ = f'INDEX(zkd_amt,{ix})'
                    e_ = f'IF(ABS(INDEX(zkd_hold,{ix}))>0.005,"其中暂扣 "&TEXT(INDEX(zkd_hold,{ix}),"#,##0.00"),"")'
                else:
                    c_, d_, e_ = '""', f'zk_T{s}', '""'
                nm_b.append(f'IF({k_i}=1,"{sec_label}","")')
                nm_c.append(c_)
                nm_d.append(d_)
                nm_e.append(e_)
            ov = (lambda body, msg='""': f'=IF({ends[-1]}>{L_ZK},{msg},{body})') if t_ == L_ZK else (lambda body, msg='': f'={body}')
            more = f'"（还有"&({ends[-1]}-{L_ZK}+1)&"项没列出来，合计照算）"'
            auto(ws, rr, 'A', ov(f'IF(AND({s_i}>0,{k_i}=1,{s_i}=1),"{SECS[secs[0]][0]}","")'))
            auto(ws, rr, 'B', ov(f'IF({s_i}=0,"",CHOOSE({s_i},{",".join(nm_b)}))', more))
            auto(ws, rr, 'C', ov(f'IF({s_i}=0,"",CHOOSE({s_i},{",".join(nm_c)}))'))
            mcell(ws, rr, 'D', ov(f'IF({s_i}=0,"",CHOOSE({s_i},{",".join(nm_d)}))'))
            auto(ws, rr, 'E', ov(f'IF({s_i}=0,"",CHOOSE({s_i},{",".join(nm_e)}))'))
        r_t = r0 + L_ZK
        total(ws, r_t, 'A', total_label)
        for c_ in 'BC':
            total(ws, r_t, c_, None)
        total(ws, r_t, 'D', '=' + '+'.join(f'zk_T{s}' for s in secs), MONEYF)
        total(ws, r_t, 'E', None)
        for c_ in 'LM':
            ws.column_dimensions[c_].hidden = True
        lined(ws, f'A{r0}:E{r_t - 1}', f'$B{r0}&$C{r0}&$D{r0}<>""')
        return r_t
    r_a = side(10, ASSETS, '资金合计')
    r_l = side(r_a + 2, LIABS, '负债合计')
    r_na = r_l + 1
    total(ws, r_na, 'A', '资产金额')
    total(ws, r_na, 'B', '资金－负债')
    total(ws, r_na, 'C', '正为资，负为债')
    total(ws, r_na, 'D', f'=D{r_a}-D{r_l}', MONEYF)
    total(ws, r_na, 'E', None)
    # ---- 核对
    rc = r_na + 2
    section(ws, rc, '核对（应该是 0）')
    na0 = ('SUMIFS(ac_open,ac_first,1)+SUMIFS(xd_ar,xd_blk,1)+SUM(qy_t)+SUM(qy_du)+SUM(qy_o)-SUM(qy_dd)-SUM(qy_l)-SUM(qy_f)'
           '-SUM(qy_w1)-SUM(qy_w2)-SUM(qy_h)+SUMIFS(qk_amt,qk_ok,1)+SUM(qy_inv)+SUMIFS(gd_net,gd_trk,1,gd_pre,1)')
    rows = [('开账那天的资产金额（含开账时在途的货）', f'=ROUND({na0},2)'),
            ('开账以来的利润总额', f'=IF(选k<0,0,SUMIFS(md_profit,md_k,"<="&选k))'),
            ('开账以来的股东投入（－提款）', '=ROUND(SUMIFS(zd_eqf,zd_d,"<="&月末日),2)'),
            ('应有的资产金额', f'=D{rc + 1}+D{rc + 2}+D{rc + 3}'),
            ('差额（资产金额－应有的）', f'=ROUND(D{r_na}-D{rc + 4},2)')]
    for j, (lab, f) in enumerate(rows):
        plain(ws, rc + 1 + j, 'B', lab)
        mcell(ws, rc + 1 + j, 'D', f, bold=(j == 4))
    nm('资金状况核对', f"'{ZK}'!$D${rc + 5}")
    # the summary on top (the lists below run to {L_ZK} lines each; the totals are under them too)
    for j, (lab, b_, c_txt, ref) in enumerate((('资金合计', '（明细见下面）', None, f'D{r_a}'), ('负债合计', '（明细见下面）', None, f'D{r_l}'),
                                                ('资产金额', '资金－负债', '正为资，负为债', f'D{r_na}'),
                                                ('核对', '应该是 0（见最下面）', None, f'D{rc + 5}'))):
        rr = 5 + j
        total(ws, rr, 'A', lab)
        total(ws, rr, 'B', b_)
        total(ws, rr, 'C', c_txt)
        total(ws, rr, 'D', f'={ref}', MONEYF)
        total(ws, rr, 'E', None)
    nm('资金合计', f"'{ZK}'!$D${r_a}")
    nm('负债合计', f"'{ZK}'!$D${r_l}")
    nm('资产金额', f"'{ZK}'!$D${r_na}")
    widths(ws, {'A': 10, 'B': 26, 'C': 34, 'D': 16, 'E': 26})
    ws.freeze_panes = 'A9'
    PRINT[ZK] = f"'{ZK}'!$A$1:$E${rc + 5}"


# ===================================================================================== 人员利润分析表
def build_rp(ws, cd):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '="人员利润分析表（"&rp_txt&"）"', 'P')
    note(ws, '① 每个人员（业务员、代理、直营）在期间里卖的货赚多少：利润＝销售金额－成本－高开返点－公司配送费－红包（红包按客户的业务员）。'
             '② B3 选的业务员（空＝①的第一个）选的年份每个月；③ 他在区间（首页的起止日期）里的每一笔。', 'P', height=34)
    selector(ws, 'B3', 'A3', '业务员')
    items = period_sel(ws, 'E3', 'D3', 'rp', '本年')
    b3 = f"'{YWC}'!$B$3"
    items += [('yw_j', f'=IF({person_idx(tr(b3))}>0,{person_idx(tr(b3))},IFERROR(INDEX(rpl_j,MATCH(1,rpl_c,0)),0))', '0'),
              ('yw_name', '=IF(yw_j=0,"",INDEX(ry_name,yw_j))', None),
              ('yw3_n', '=COUNTIF(xd_ywk,">0")', '0')]
    # ---- ① every person
    def prow_(i, rr, c):
        a = c
        x = lambda col_: f'SUMIF(xd_rpk,{i},xd_{col_})'
        hb = f'SUMIFS(hb_amt,hb_sp,{i},hb_ok,1,hb_mend,">"&rp_lo,hb_mend,"<="&rp_hi)'
        f = {'j': i}
        on = f'INDEX(ry_first,{i})=1'
        for k in ('amt', 'cost', 'gkp', 'fee', 'burp', 'djamt', 'net', 'self'):
            f[k] = f'=IF({on},{x(k)},0)'
        f['hb'] = f'=IF({on},{hb},0)'
        f['f'] = f'=IF(ABS({a("amt")})+ABS({a("cost")})+ABS({a("hb")})>=0.005,1,0)'
        f['c'] = cum(a, 'c', i, rr, 'f')
        return f
    cd_table(cd, 'rpl', ['j', 'amt', 'cost', 'gkp', 'fee', 'burp', 'djamt', 'net', 'self', 'hb', 'f', 'c'], N_RY, prow_)
    hidden_names(ws, items, 'T', 'U')
    for c_ in 'TU':
        ws.column_dimensions[c_].hidden = True
    section(ws, 5, '="① 每个人员（"&rp_txt&"）"')
    h1 = [('A', '人员'), ('B', '事业部'), ('C', '销售金额'), ('D', '成本金额'), ('E', '毛利'), ('F', '高开返点'), ('G', '公司配送费'),
          ('H', '红包'), ('I', '利润'), ('J', '利润率'), ('K', '底价金额'), ('L', '高开净额\n（公司发）'), ('M', '业务结算自留')]
    heads_at(ws, 6, h1, height=34)
    r_t = 7
    total(ws, r_t, 'A', '合计')
    r_n = r_t + 1
    plain(ws, r_n, 'A', '（没有业务员的）')
    r0 = r_n + 1
    tot = lambda col_: f'SUMIFS(xd_{col_},xd_blk,2,xd_d,">"&rp_lo,xd_d,"<="&rp_hi)'
    def vals(get, hb):
        return {'C': get('amt'), 'D': get('cost'), 'F': get('gkp'), 'G': f'{get("fee")}-{get("burp")}', 'H': hb,
                'K': get('djamt'), 'L': get('net'), 'M': get('self')}
    for k in range(1, N_RY + 1):
        rr = r0 + k - 1
        helper(ws, rr, 'S', f'=IFERROR(MATCH({k},rpl_c,0),0)', '0')
        ix = f'$S{rr}'
        e = lambda body: f'=IF({ix}=0,"",{body})'
        auto(ws, rr, 'A', e(f'INDEX(ry_name,{ix})'))
        auto(ws, rr, 'B', e(f'IF(INDEX(ry_dept,{ix})>0,INDEX(dept_name,INDEX(ry_dept,{ix})),"")'))
        for c_, v in vals(lambda kk: f'INDEX(rpl_{kk},{ix})', f'INDEX(rpl_hb,{ix})').items():
            mcell(ws, rr, c_, e(v))
        mcell(ws, rr, 'E', e(f'C{rr}-D{rr}'))
        mcell(ws, rr, 'I', e(f'E{rr}-F{rr}-G{rr}-H{rr}'))
        auto(ws, rr, 'J', f'=IF(OR({ix}=0,N(C{rr})=0),"",I{rr}/C{rr})', PCTF)
    r1 = r0 + N_RY - 1
    hb_all = f'SUMIFS(hb_amt,hb_ok,1,hb_mend,">"&rp_lo,hb_mend,"<="&rp_hi)'
    for c_, v in vals(tot, hb_all).items():
        total(ws, r_t, c_, '=' + v, MONEYF)
        mcell(ws, r_n, c_, f'={c_}{r_t}-SUM({c_}{r0}:{c_}{r1})')
    for rr_ in (r_t, r_n):
        mcell(ws, rr_, 'E', f'=C{rr_}-D{rr_}', bold=(rr_ == r_t))
        mcell(ws, rr_, 'I', f'=E{rr_}-F{rr_}-G{rr_}-H{rr_}', bold=(rr_ == r_t))
        auto(ws, rr_, 'J', f'=IF(N(C{rr_})=0,"",I{rr_}/C{rr_})', PCTF)
    total(ws, r_t, 'B', None)
    ws.column_dimensions['S'].hidden = True
    lined(ws, f'A{r0}:M{r1}', f'$A{r0}<>""')
    # ---- ② the selected person by month
    s2 = r1 + 2
    section(ws, s2, '="② "&yw_name&" "&选年&"年每个月"')
    h2 = [('A', '月份'), ('B', '销售金额'), ('C', '成本金额'), ('D', '毛利'), ('E', '底价金额'), ('F', '高开'), ('G', '业务员承担\n（扣点、运费）'),
          ('H', '高开净额\n（公司发）'), ('I', '业务结算自留'), ('J', '公司配送费'), ('K', '红包'), ('L', '利润'), ('M', '底价结算应交'),
          ('N', '发的钱'), ('O', '月末应付他')]
    heads_at(ws, s2 + 1, h2, height=34)
    m0 = s2 + 2
    for m in range(1, 13):
        rr = m0 + m - 1
        mi_ = f'(选年*12+{m})'
        x = lambda col_, extra='': f'SUMIFS(xd_{col_},xd_ywm,{mi_}{extra})'          # xd_ywm = 月序 of this 业务员's rows
        mend = f'DATE(选年,{m + 1},0)'
        plain(ws, rr, 'A', f'{m}月')
        g = lambda body: f'=IF(yw_j=0,"",{body})'
        mcell(ws, rr, 'B', g(x('amt')))
        mcell(ws, rr, 'C', g(x('cost')))
        mcell(ws, rr, 'D', g(f'B{rr}-C{rr}'))
        mcell(ws, rr, 'E', g(x('djamt', f',xd_rt,{RT["业务员"]}')))
        mcell(ws, rr, 'F', g(x('gkp')))
        mcell(ws, rr, 'G', g(x('burp')))
        mcell(ws, rr, 'H', g(x('net')))
        mcell(ws, rr, 'I', g(x('self')))
        mcell(ws, rr, 'J', g(f'{x("fee")}-{x("burp")}'))
        mcell(ws, rr, 'K', g(f'SUMIFS(hb_amt,hb_sp,yw_j,hb_mi,{mi_},hb_ok,1)'))
        mcell(ws, rr, 'L', g(f'D{rr}-F{rr}-J{rr}-K{rr}'))
        mcell(ws, rr, 'M', g(x('ar', f',xd_pid,{3 * PIDM}+yw_j')))
        mcell(ws, rr, 'N', g(f'-SUMIFS(zd_w1f,zd_prow,{POFF[3]}+yw_j,zd_mi,{mi_})'))
        bal = (f'SUMIFS(qy_w1,qy_prow,{POFF[3]}+yw_j)+SUMIFS(xd_net,xd_sp,yw_j,xd_blk,2,xd_d,"<="&{mend})'
               f'+SUMIFS(tz_w1,tz_prow,{POFF[3]}+yw_j,tz_d,"<="&{mend})+SUMIFS(zd_w1f,zd_prow,{POFF[3]}+yw_j,zd_d,"<="&{mend})')
        mcell(ws, rr, 'O', g(f'IF({mend}<报_开账日,"",{bal})'))
    m1 = m0 + 11
    total(ws, m1 + 1, 'A', '全年')
    for c_ in 'BCDEFGHIJKLMN':
        total(ws, m1 + 1, c_, f'=SUM({c_}{m0}:{c_}{m1})', MONEYF)
    # ---- ③ his lines in 区间
    s3 = m1 + 3
    section(ws, s3, '="③ "&yw_name&" 每一笔（"&区间&"）"')
    heads_at(ws, s3 + 1, [('A', '日期'), ('B', '客户'), ('C', '商业'), ('D', '商品'), ('E', '数量'), ('F', '单价'), ('G', '金额'),
                          ('H', '底价金额'), ('I', '高开'), ('J', '承担'), ('K', '高开净额'), ('L', '结算方式'), ('M', '回款'),
                          ('N', '成本金额'), ('O', '利润')])
    d0 = s3 + 2
    small_keys(ws, d0, L_YW, 'xd_ywk', 'R', 'yw3_n')
    for t in range(1, L_YW + 1):
        rr = d0 + t - 1
        k = f'$R{rr}'
        x = f'MOD({k},{SKM})'
        e = lambda body: f'=IF({k}=0,"",{body})'
        g = lambda n: f'INDEX({n},{x})'
        auto(ws, rr, 'A', e(g('xd_d')), DATE)
        auto(ws, rr, 'B', e(g('xd_cus_t')))
        auto(ws, rr, 'C', e(g('xd_biz_t')))
        auto(ws, rr, 'D', e(g('xd_prod_t')))
        auto(ws, rr, 'E', e(g('xd_q')), QTYF)
        auto(ws, rr, 'F', e(g('xd_price')), QTYF)
        for c_, n in zip('GHIJK', ('xd_amt', 'xd_djamt', 'xd_gk', 'xd_burden', 'xd_net')):
            mcell(ws, rr, c_, e(g(n)))
        auto(ws, rr, 'L', e(SETTLE_TXT.format(blk=g('xd_blk'), js=g('xd_js'))))
        auto(ws, rr, 'M', e(f'IF({g("xd_arpos")}<=0,"",IF({g("xd_openq")}<=0.005,"已回",IF({g("xd_openq")}<{g("xd_arpos")}-0.005,"部分","未回")))'))
        mcell(ws, rr, 'N', e(g('xd_cost')))
        mcell(ws, rr, 'O', e(f'{g("xd_amt")}-{g("xd_cost")}-{g("xd_gkp")}-{g("xd_fee")}+{g("xd_burp")}'))
    lined(ws, f'A{d0}:O{d0 + L_YW - 1}', f'$A{d0}<>""')
    widths(ws, {'A': 12, 'B': 30, 'C': 14, 'D': 22, 'E': 13, 'F': 13, 'G': 13, 'H': 13, 'I': 13, 'J': 12, 'K': 13, 'L': 13, 'M': 13,
                'N': 13, 'O': 13})
    ws.freeze_panes = 'A5'
    PRINT[YWC] = f"'{YWC}'!$A$1:$O${d0 + L_YW - 1}"


# ===================================================================================== 客户利润分析表
def build_kl(ws, cd):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '="客户利润分析表（"&kl_txt&"）"', 'L')
    note(ws, '每个客户在期间里的销售和利润（按销售金额从大到小）：利润＝销售金额－成本金额－高开返点－公司配送费－红包。'
             '成本＝加权平均进价（厂家直发＝进货价）；高开返点＝业务员底价以上的部分；公司配送费＝分到的商业费用－业务员承担的扣点和运费；'
             '红包＝直营红包费用登记的这个客户的。黄格子：期间（本月／本年／区间，区间＝首页的起止日期）、只看一个业务员。', 'L', height=46)
    items = period_sel(ws, 'B3', 'A3', 'kl', '本年')
    selector(ws, 'E3', 'D3', '业务员')
    items += [('kl_sp', f"={person_idx(tr(chr(39) + KLR + chr(39) + '!$E$3'))}", '0')]
    def krow(i, rr, c):
        a = c
        x = lambda col_: f'SUMIF(xd_klk,{i},xd_{col_})'          # xd_klk = 客户 of the rows in the period (业务员 selection)
        hb = f'SUMIFS(hb_amt,hb_cus,{i},hb_ok,1,hb_mend,">"&kl_lo,hb_mend,"<="&kl_hi)'
        f = {}
        for k in ('amt', 'cost', 'gkp', 'fee', 'burp'):
            f[k] = f'=IF(INDEX(kh_first,{i})=1,{x(k)},0)'
        f['hb'] = f'=IF(AND(INDEX(kh_first,{i})=1,OR(kl_sp=0,INDEX(kh_sp,{i})=kl_sp)),{hb},0)'
        f['f'] = f'=IF(ABS({a("amt")})+ABS({a("cost")})+ABS({a("hb")})>=0.005,1,0)'
        f['sk'] = f'=IF({a("f")}=1,ROUND({a("amt")}*100,0)*10000+{10000 - i},-9E+15)'
        return f
    assert N_KH < 10000
    cd_table(cd, 'kl', ['amt', 'cost', 'gkp', 'fee', 'burp', 'hb', 'f', 'sk'], N_KH, krow)
    items += [('kl_n', '=SUM(kl_f)', '0')]
    hidden_names(ws, items, 'R', 'S')
    for c_ in 'RS':
        ws.column_dimensions[c_].hidden = True
    hd = [('A', '客户'), ('B', '区域'), ('C', '业务员'), ('D', '销售金额'), ('E', '成本金额'), ('F', '毛利'), ('G', '毛利率'), ('H', '高开返点'),
          ('I', '公司配送费'), ('J', '红包'), ('K', '利润'), ('L', '利润率')]
    heads_at(ws, 5, hd)
    r_t, r_o = 6, 7
    total(ws, r_t, 'A', '合计（下面的客户）')
    plain(ws, r_o, 'A', '利润分析表里不分客户的（客户折让、返点配送类费用、没分出去的商业费用、调整）')
    r0 = 8
    for k in range(1, L_KL + 1):
        rr = r0 + k - 1
        helper(ws, rr, 'P', f'=IF({k}>kl_n,0,IFERROR(MATCH(LARGE(kl_sk,{k}),kl_sk,0),0))', '0')
        ix = f'$P{rr}'
        e = lambda body: f'=IF({ix}=0,"",{body})'
        g = lambda n: f'INDEX({n},{ix})'
        auto(ws, rr, 'A', e(g('kh_name')))
        auto(ws, rr, 'B', e(g('kh_region')))
        auto(ws, rr, 'C', e(g('kh_sp_t')))
        mcell(ws, rr, 'D', e(g('kl_amt')))
        mcell(ws, rr, 'E', e(g('kl_cost')))
        mcell(ws, rr, 'F', e(f'D{rr}-E{rr}'))
        auto(ws, rr, 'G', f'=IF(OR({ix}=0,N(D{rr})=0),"",F{rr}/D{rr})', PCTF)
        mcell(ws, rr, 'H', e(g('kl_gkp')))
        mcell(ws, rr, 'I', e(f'{g("kl_fee")}-{g("kl_burp")}'))
        mcell(ws, rr, 'J', e(g('kl_hb')))
        mcell(ws, rr, 'K', e(f'F{rr}-H{rr}-I{rr}-J{rr}'))
        auto(ws, rr, 'L', f'=IF(OR({ix}=0,N(D{rr})=0),"",K{rr}/D{rr})', PCTF)
    r1 = r0 + L_KL - 1
    if True:
        for c_ in 'DEFHIJK':
            total(ws, r_t, c_, f'=SUM({c_}{r0}:{c_}{r1})', MONEYF)
        total(ws, r_t, 'G', f'=IF(D{r_t}=0,"",F{r_t}/D{r_t})', PCTF)
        total(ws, r_t, 'L', f'=IF(D{r_t}=0,"",K{r_t}/D{r_t})', PCTF)
        for c_ in 'BC':
            total(ws, r_t, c_, None)
        # the rest of the 利润分析表 (only for 本月／本年 without a 业务员)
        md = lambda k: f'IF(kl_mode=2,SUMIFS(md_{k},md_y,选年,md_k,"<="&选k,md_k,">=0"),IF({in_k("选k")},INDEX(md_{k},选k+1),0))'
        whole = {'D': md('sales'), 'E': md('mat'), 'H': f'{md("rpt")}-{md("hb")}', 'I': md('dist'), 'J': md('hb')}
        cond = 'OR(kl_mode=3,kl_sp>0)'
        for c_, v in whole.items():
            mcell(ws, r_o, c_, f'=IF({cond},"",{v}-{c_}{r_t})')
        mcell(ws, r_o, 'F', f'=IF({cond},"",D{r_o}-E{r_o})')
        mcell(ws, r_o, 'K', f'=IF({cond},"",F{r_o}-H{r_o}-I{r_o}-J{r_o})')
    ws.row_dimensions[r_o].height = 46
    ws.cell(r_o, 1).alignment = A_WRAP
    ws.column_dimensions['P'].hidden = True
    lined(ws, f'A{r0}:L{r1}', f'$A{r0}<>""')
    widths(ws, {'A': 44, 'B': 9, 'C': 10, 'D': 14, 'E': 14, 'F': 14, 'G': 9, 'H': 13, 'I': 13, 'J': 12, 'K': 14, 'L': 9})
    ws.freeze_panes = 'B6'
    PRINT[KLR] = f"'{KLR}'!$A$1:$L${r1}"


# ===================================================================================== 首页
TOC = [(PLS, '营业利润表：本月、本年累计、每个月'), (ZK, '资产负债表（资金状况）：资金、负债、资产金额（月末）'),
       (CB, '产品利润分析：每个商品的成本、底价、销售、高开返点、配送费、红包、毛利'),
       (YWC, '人员利润分析表：每个业务员（代理、直营）的销售和利润；一个业务员每个月、每一笔'),
       (KLR, '客户利润分析表：每个客户的销售、成本、毛利、高开返点、配送费、红包、利润（本月／本年／区间）'),
       (YSH, '应收汇总：每个客户（商业、业务员）期初、本期、期末、超期、帐龄（起止日期）'), (YSM, '应收明细：一个对象的单子和回款'),
       (WHK, '未回款：还没回款的单子（可以按业务员、客户、商业看）'), (YFH, '应付汇总：厂家货款、商业费用、高开返点、工资、红包'),
       (YFM, '应付明细：一个对象的应付和付款'), (KXS, '客户销售：每个客户每个月、全年的销售额'), (GJX, '供应商进货：每个厂家每个月、全年的来货'),
       (YWG, '业务员工资：高开返点（暂扣、补发）、业务结算自留、底价结算应交、后勤工资'),
       (GPF, '过票费用：每个商业每个月的管理费、发票费、高开费、快递费、纸张费'), (HBH, '红包汇总：每个连锁的应返、已发'),
       (BZJ, '保证金台账：上游、下游'), (FYM, '费用明细：营业费用每个月、收支类别每个月'),
       (SJJ, '数据检查：录入本有问题的行（隐藏的表，取消隐藏就看得到）')]


def build_home(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '=公司名&" 财务报表（"&期间&"）"', 'H')
    note(ws, '黄格子可以选：年份、月份（空＝最后一笔记录的月份），起始日期、截止日期（应收应付、查询、未回款、区间用，空＝今年 1 月 1 日到最后一笔记录）。'
             '这本用外部链接读录入本：两个文件放在同一个文件夹，打开时选“更新链接”；没更新时用上次保存时存下的录入本的数（不会变成 0）。',
         'H', height=40)
    selector(ws, 'B4', 'A4', '年份', '0')
    selector(ws, 'D4', 'C4', '月份', '0')
    selector(ws, 'F4', 'E4', '起始日期', DATE)
    selector(ws, 'H4', 'G4', '截止日期', DATE)
    plain(ws, 5, 'A', '现在看')
    auto(ws, 5, 'B', '=期间')
    plain(ws, 5, 'C', '区间')
    ws.merge_cells('D5:F5')
    auto(ws, 5, 'D', '=区间')
    plain(ws, 5, 'G', '最后记录')
    auto(ws, 5, 'H', '=报_最后日', DATE)
    section(ws, 7, '本月和本年')
    heads_at(ws, 8, [('A', '项目'), ('B', '本月'), ('C', '本年累计')])
    for j, (lab, k) in enumerate([('营业收入', 'rev'), ('营业成本', 'cost'), ('营业费用', 'exp'), ('利润总额', 'profit')]):
        rr = 9 + j
        plain(ws, rr, 'A', lab)
        mcell(ws, rr, 'B', f"='{PLS}'!D{PL_ROW[k]}")
        mcell(ws, rr, 'C', f"='{PLS}'!E{PL_ROW[k]}")
    section(ws, 7, '月末', 'E')
    heads_at(ws, 8, [('E', '项目'), ('F', '金额')])
    for j, (lab, f) in enumerate([('资金合计', '=资金合计'), ('负债合计', '=负债合计'), ('资产金额', '=资产金额'),
                                  ('资产负债表核对（应该是 0）', '=资金状况核对')]):
        rr = 9 + j
        plain(ws, rr, 'E', lab)
        mcell(ws, rr, 'F', f)
    section(ws, 14, '录入检查（详细见【数据检查】）')
    heads_at(ws, 15, [('A', '录入本的表'), ('B', '红字（这一行不算）'), ('C', '注意（算了，看一下）')])
    nm('首页检查行', f"'{HOME}'!$A$16")
    section(ws, 14, '报表目录', 'E')
    for j, (sheet, text) in enumerate(TOC):
        link(ws, 15 + j, 'E', sheet, sheet)
        c = ws.cell(15 + j, 6, text.split('：', 1)[1] if '：' in text else text)
        c.font = F_NOTE
    widths(ws, {'A': 24, 'B': 20, 'C': 20, 'D': 14, 'E': 24, 'F': 70, 'G': 10, 'H': 12})
