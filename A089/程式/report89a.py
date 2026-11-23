"""首页, 营业利润表, 成本分析, 年度目标, 资金状况 of the A089 report book."""
from rbase89 import *
import plitems89 as PI

PL_ROW0 = 5                                   # 营业利润表: first line row
PL_ROW = {k: PL_ROW0 + i for i, (k, _l, _t) in enumerate(PI.PL_LINES)}
L_ZK = 12 if SMALL else 80                    # 资金状况 list rows per side


def build(sh, r):
    build_pl(sh[PLS])
    build_cb(sh[CB], sh[CD])
    build_nd(sh[ND])
    build_zk(sh[ZK], sh[CD])
    build_home(sh[HOME])


def in_k(k):
    return f'AND({k}>=0,{k}<{NM})'


# ===================================================================================== 营业利润表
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
            e = (f'=SUMIFS(md_{k},md_y,选年,md_k,"<="&选k,md_k,">=0")'
                 f'+IF(选年=YEAR(报_开账日),SUMIFS(lp_amt,lp_key,"{k}"),0)')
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
             'dist': '商业费用（费用单或测算）＋配送类费用－业务员承担的扣点', 'rpt': '业务员高开＋提成＋返利红包＋返点类费用±业务员扣款补发',
             'rebate': '厂家返利', 'e1': '后勤工资（实付＋扣预支）＋薪酬类费用', 'e14': '坏账核销'}
    for k, t in notes.items():
        c = ws.cell(PL_ROW[k], 18, t)
        c.font = F_NOTE
    r_end = PL_ROW['profit']
    ws.cell(r_end + 2, 1, '开账以前的月份：本年累计加上【历史数据】② 的开账前本年累计（每个月的数在年度目标表）。').font = F_NOTE
    widths(ws, {'A': 30, 'B': 6, 'C': 15, 'D': 15, 'E': 15, 'R': 46})
    for m in range(1, 13):
        ws.column_dimensions[CL(5 + m)].width = 14
    ws.freeze_panes = 'C5'
    PRINT[PLS] = f"'{PLS}'!$A$1:$E${r_end}"


# ===================================================================================== 成本分析
def build_cb(ws, cd):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '=选年&"年"&选月&"月份 "&IF(成本期=1,"（本年累计）","")&"成本分析汇总表"', 'H')
    selector(ws, 'B3', 'A3', '本月／本年（空＝本月）', name=None)
    from ebase89 import dv as _dv
    _dv(ws, '本月,本年', 'B3')
    hidden_names(ws, [('成本期', f"=IF(TRIM('{CB}'!$B$3&\"\")=\"本年\",1,0)", '0'),
                      ('成本lo', '=IF(成本期=1,年初点,月初前)', DATE), ('成本hi', '=月末日', DATE)], 'K', 'L')
    ws.column_dimensions['K'].hidden = True
    ws.column_dimensions['L'].hidden = True
    cols = ['B', 'C', 'D', 'E', 'F', 'G', 'H']
    names = ['成本金额', '底价金额', '销售金额', '返点', '公司配送费', '提成', '毛利']
    pr = per('xd_d', '成本lo', '成本hi')
    md = lambda k: f'IF(成本期=1,SUMIFS(md_{k},md_y,选年,md_k,"<="&选k,md_k,">=0"),IF({in_k("选k")},INDEX(md_{k},选k+1),0))'
    # ---- ① 各事业部
    section(ws, 4, '① 各事业部')
    heads_at(ws, 5, [('A', '事业部')] + list(zip(cols, names)))
    r_tot = 6
    total(ws, r_tot, 'A', '合计（＝营业利润表）')
    tot = {'B': md('mat'), 'C': md('dj'), 'D': md('sales'), 'E': f'{md("rpt")}-{md("tc")}', 'F': md('dist'), 'G': md('tc')}
    for c_, f in tot.items():
        total(ws, r_tot, c_, '=' + f, MONEYF)
    total(ws, r_tot, 'H', f'=D{r_tot}-B{r_tot}-E{r_tot}-F{r_tot}-G{r_tot}', MONEYF)
    r_un = r_tot + 1
    plain(ws, r_un, 'A', '未分（没有事业部的、没分出去的费用、调整）')
    d0 = r_un + 1
    for i in range(1, N_DEPT + 1):
        rr = d0 + i - 1
        auto(ws, rr, 'A', f'=INDEX(dept_name,{i})&""')
        g = lambda body: f'=IF(A{rr}="",0,{body})'
        hb = f'SUMIFS(hb_amt,hb_dept,{i},hb_ok,1,hb_mend,">"&成本lo,hb_mend,"<="&成本hi)'
        zpl = lambda item: f'SUMIFS(zd_plx,zd_cls,{CT["费用"]},zd_pli,{PLI[item]},zd_dept,{i},{per("zd_d", "成本lo", "成本hi")})'
        x = lambda col_: f'SUMIF(xd_cbd,{i},{col_})'          # xd_cbd = 事业部 of the rows in the period (−1 outside)
        mcell(ws, rr, 'B', g(x('xd_cost')))
        mcell(ws, rr, 'C', g(x('xd_djamt')))
        mcell(ws, rr, 'D', g(x('xd_amt')))
        mcell(ws, rr, 'E', g(f'{x("xd_gk")}+{hb}+{zpl("返点成本")}'))
        mcell(ws, rr, 'F', g(f'{x("xd_fee")}-{x("xd_burden")}+{zpl("配送成本")}'))
        mcell(ws, rr, 'G', g(x('xd_tc')))
        mcell(ws, rr, 'H', f'=D{rr}-B{rr}-E{rr}-F{rr}-G{rr}')
    d1 = d0 + N_DEPT - 1
    for c_ in cols:
        mcell(ws, r_un, c_, f'={c_}{r_tot}-SUM({c_}{d0}:{c_}{d1})')
    lined(ws, f'A{d0}:H{d1}', f'$A{d0}<>""')
    # ---- ② 单品
    p_sec = d1 + 2
    section(ws, p_sec, '② 单品')
    heads_at(ws, p_sec + 1, [('A', '商品名称')] + list(zip(cols, ['成本金额', '底价金额', '销售金额', '高开返点', '公司配送费', '提成', '毛利'])))
    p_tot = p_sec + 2
    total(ws, p_tot, 'A', '合计（＝营业利润表）')
    for c_ in cols:
        total(ws, p_tot, c_, f'={c_}{r_tot}', MONEYF)
    p_un = p_tot + 1
    plain(ws, p_un, 'A', '未分（红包、返点配送费用、没分出去的、调整）')
    # product activity list on 查询底稿
    def cbrow(i, rr, c):
        a = c
        x = lambda col_: f'SUMIF(xd_cbq,{i},{col_})'          # xd_cbq = 商品 of the rows in the period (−1 outside)
        return {'act': f'=IF(INDEX(sp_name,{i})="",0,IF(ABS({x("xd_amt")})+ABS({x("xd_cost")})+ABS({x("xd_djamt")})>=0.005,1,0))',
                'cum': f'={"0" if i == 1 else a("cum").replace(str(rr), str(rr - 1))}+{a("act")}'}
    cd_table(cd, 'cbp', ['act', 'cum'], N_SP, cbrow)
    q0 = p_un + 1
    for k in range(1, N_SP + 1):
        rr = q0 + k - 1
        helper(ws, rr, 'J', f'=IFERROR(MATCH({k},cbp_cum,0),0)', '0')
        p = f'$J{rr}'
        auto(ws, rr, 'A', f'=IF({p}=0,"",INDEX(sp_name,{p}))')
        g = lambda body: f'=IF({p}=0,"",{body})'
        x = lambda col_: f'SUMIF(xd_cbq,{p},{col_})'
        mcell(ws, rr, 'B', g(x('xd_cost')))
        mcell(ws, rr, 'C', g(x('xd_djamt')))
        mcell(ws, rr, 'D', g(x('xd_amt')))
        mcell(ws, rr, 'E', g(x('xd_gk')))
        mcell(ws, rr, 'F', g(f'{x("xd_fee")}-{x("xd_burden")}'))
        mcell(ws, rr, 'G', g(x('xd_tc')))
        mcell(ws, rr, 'H', f'=IF({p}=0,"",D{rr}-B{rr}-E{rr}-F{rr}-G{rr})')
    q1 = q0 + N_SP - 1
    for c_ in cols:
        mcell(ws, p_un, c_, f'={c_}{p_tot}-SUM({c_}{q0}:{c_}{q1})')
    ws.column_dimensions['J'].hidden = True
    lined(ws, f'A{q0}:H{q1}', f'$A{q0}<>""')
    ws.cell(5, 10).value = None
    note_r = 2
    ws.merge_cells(f'A{note_r}:H{note_r}')
    c = ws.cell(note_r, 1, '毛利＝销售金额－成本金额－返点－公司配送费－提成；返点＝业务员的高开（底价以上）＋返利红包＋返点类费用；公司配送费＝分到的商业费用'
                         '－业务员承担的扣点＋配送类费用。事业部＝业务员的事业部。')
    c.font, c.alignment = F_NOTE, A_WRAP
    ws.row_dimensions[note_r].height = 32
    widths(ws, {'A': 44, 'B': 14, 'C': 14, 'D': 14, 'E': 14, 'F': 14, 'G': 12, 'H': 14})
    ws.freeze_panes = 'B6'
    PRINT[CB] = f"'{CB}'!$A$1:$H${q1}"


# ===================================================================================== 年度目标
def build_nd(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '=选年&"年 年计划目标情况汇总表"', 'Q')
    note(ws, '年目标在录入本【任务目标】（对象类型＝公司）；开账以前的月份用【历史数据】① 的月度汇总，开账以后按录入的算（销售额＝营业收入，毛利＝营业收入－营业成本，'
             '费用＝营业费用，利润＝利润总额）。', 'Q', height=32)
    heads_at(ws, 4, [('A', '月份'), ('B', '年目标')] + [(CL(2 + m), f'{m}月') for m in range(1, 13)]
             + [('O', '合计'), ('P', '完成率'), ('Q', '距离目标')])
    rows = [('年度销售额', 'rev', 'sales', '销售额'), ('年度毛利', 'gp', 'gp', '毛利'), ('年度费用', 'exp', 'exp', '费用'),
            ('年度利润', 'profit', 'profit', '利润')]
    for i, (label, mk, lk, metric) in enumerate(rows):
        rr = 5 + i
        plain(ws, rr, 'A', '="' + str('') + '"&选年&"' + label[2:] + '"').value = f'=选年&"年度{label[2:]}"'
        mcell(ws, rr, 'B', f'=SUMIFS(rw_target,rw_ok,1,rw_y,选年,rw_ot,1,rw_mt,{RM[metric]})')
        for m in range(1, 13):
            mi_ = f'(选年*12+{m})'
            k = f'({mi_}-报_开账mi)'
            mcell(ws, rr, CL(2 + m), f'=IF({mi_}<报_开账mi,IF(SUMIFS(lm_{lk},lm_mi,{mi_})=0,"",SUMIFS(lm_{lk},lm_mi,{mi_})),'
                                     f'IF(AND({k}>=0,{k}<{NM},{mi_}<=选mi),INDEX(md_{mk},{k}+1),""))')
        total(ws, rr, 'O', f'=SUM(C{rr}:N{rr})', MONEYF)
        auto(ws, rr, 'P', f'=IF(B{rr}=0,"",O{rr}/B{rr})', PCTF)
        mcell(ws, rr, 'Q', f'=IF(B{rr}=0,"",B{rr}-O{rr})')
    widths(ws, {'A': 16, 'B': 15, 'O': 15, 'P': 10, 'Q': 15})
    for m in range(1, 13):
        ws.column_dimensions[CL(2 + m)].width = 13
    PRINT[ND] = f"'{ND}'!$A$1:$Q$8"


# ===================================================================================== 资金状况
def build_zk(ws, cd):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '="资金状况汇总表（截至"&TEXT(月末日,"yyyy年m月d日")&"）"', 'E')
    note(ws, '首页选的月份的月末（开账以前的月份＝开账那天）。资金－负债＝资产金额（正为资，负为债）。应收账款按商业（还没回款的单子按出库的商业分）；库存＝每个商业的数量×那个月的加权平均进价；'
             '应付高开提成按业务员的事业部（暂扣＝客户还没回款的那部分）。最下面核对：净资产的变动＝开账以来的利润＋股东投入－提款，应该是 0。', 'E', height=44)
    heads_at(ws, 4, [('A', '类别'), ('B', '项目'), ('C', '明细'), ('D', '金额'), ('E', '备注')])
    # ---- 查询底稿: section lists
    def zrow(i, rr, c):
        a = c
        g = lambda name: f'INDEX({name},{i})'
        f = {
            's2': f'=IF(AND({g("wd_first")}=1,{g("wd_due")}>0.005),1,0)',
            's3': f'=IF(AND({g("wd_first")}=1,{g("wd_oe")}>0.005),1,0)',
            's4': f'=IF(AND({g("wd_first")}=1,{g("wd_t")}=4,{g("wd_te")}>0.005),1,0)',
            's8': f'=IF(AND({g("wd_first")}=1,{g("wd_le")}>0.005),1,0)',
            's9': f'=IF(AND({g("wd_first")}=1,{g("wd_dde")}>0.005),1,0)',
            's10': f'=IF(AND({g("wd_first")}=1,{g("wd_t")}=4,{g("wd_te")}<-0.005),1,0)',
            's11': f'=IF(AND({g("wd_first")}=1,{g("wd_t")}=2,ABS({g("wd_fe")})>0.005),1,0)',
            's12': f'=IF(AND({g("wd_first")}=1,{g("wd_t")}=3,ABS({g("wd_w2e")})>0.005),1,0)',
            's16': f'=IF(AND({g("wd_first")}=1,{g("wd_oe")}<-0.005),1,0)',
            'ys': f'=IF(AND({g("wd_first")}=1,{g("wd_t")}<4),MAX(0,-{g("wd_te")}),0)',
        }
        for s in ('s2', 's3', 's4', 's8', 's9', 's10', 's11', 's12', 's16'):
            f['c' + s] = f'={"0" if i == 1 else a("c" + s).replace(str(rr), str(rr - 1))}+{a(s)}'
        return f
    pk = ['s2', 's3', 's4', 's8', 's9', 's10', 's11', 's12', 's16', 'ys'] + ['cs2', 'cs3', 'cs4', 'cs8', 'cs9', 'cs10', 'cs11', 'cs12', 'cs16']
    cd_table(cd, 'zkp', pk, N_PARTY, zrow)
    def brow(i, rr, c):
        a = c
        f = {'name': f'=INDEX(sy_name,{i})&""',
             'ar': f'=IF({a("name")}="",0,ROUND(SUMIFS(xd_opene,xd_gbiz,{i}),2))',
             'inv': (f'=IF(OR({a("name")}="",AND(INDEX(sy_type,{i})<>{ST["过票商业"]},INDEX(sy_type,{i})<>{ST["自营"]})),0,'
                     f'ROUND(SUMPRODUCT(kb_q{i},kb_avg)+INDEX(wd_inv0,{POFF[2] + i}),2))')}
        f['s5'] = f'=IF(ABS({a("ar")})>0.005,1,0)'
        f['s6'] = f'=IF(ABS({a("inv")})>0.005,1,0)'
        f['cs5'] = f'={"0" if i == 1 else a("cs5").replace(str(rr), str(rr - 1))}+{a("s5")}'
        f['cs6'] = f'={"0" if i == 1 else a("cs6").replace(str(rr), str(rr - 1))}+{a("s6")}'
        return f
    cd_table(cd, 'zkb', ['name', 'ar', 'inv', 's5', 's6', 'cs5', 'cs6'], N_SY, brow, text_keys=('name',))
    def drow(i, rr, c):
        a = c
        d = i if i <= N_DEPT else 0
        f = {'name': f'=INDEX(dept_name,{i})&""' if i <= N_DEPT else '="没有事业部的"',
             'amt': (f'=IF({a("name")}="",0,ROUND(SUMIFS(wd_w1e,wd_t,3,wd_dept,{d})+SUMIFS(qy_w1,qy_prow,0,qy_odept,{d}),2))'),
             'hold': f'=IF({a("name")}="",0,ROUND(SUMIFS(wd_hold,wd_t,3,wd_dept,{d}),2))'}
        f['s13'] = f'=IF(ABS({a("amt")})>0.005,1,0)'
        f['cs13'] = f'={"0" if i == 1 else a("cs13").replace(str(rr), str(rr - 1))}+{a("s13")}'
        return f
    cd_table(cd, 'zkd', ['name', 'amt', 'hold', 's13', 'cs13'], N_DEPT + 1, drow, text_keys=('name',))
    def arow(i, rr, c):
        a = c
        return {'s1': f'=IF(INDEX(ac_first,{i})=1,1,0)',
                'cs1': f'={"0" if i == 1 else a("cs1").replace(str(rr), str(rr - 1))}+{a("s1")}'}
    cd_table(cd, 'zka', ['s1', 'cs1'], N_ACC, arow)
    # ---- section totals (hidden H:I) and singles
    pend = 'SUMIFS(zd_pend,zd_d,"<="&月末日)'
    qo = 'SUMIFS(qy_o,qy_prow,0)'
    T = {
        1: 'SUMIFS(ac_be,ac_first,1)', 2: 'SUM(wd_due)', 3: f'SUMIFS(wd_oe,wd_oe,">0")+MAX(0,{qo})',
        4: 'SUMIFS(wd_te,wd_t,4,wd_te,">0")', 5: 'SUMIFS(wd_te,wd_t,"<4",wd_te,">0")',
        6: ('SUMIFS(qk_amt,qk_ok,1)+SUMIFS(gd_amt,gd_tr,1,gd_d,"<="&月末日)-SUMIFS(xd_cost,xd_tr,1,xd_d,"<="&月末日)'
            '+SUM(wd_inv0)'), 7: f'MAX(0,{pend})',
        8: 'SUM(wd_le)', 9: 'SUM(wd_dde)', 10: '-SUMIFS(wd_te,wd_t,4,wd_te,"<0")', 11: 'SUMIFS(wd_fe,wd_t,2)',
        12: 'SUMIFS(wd_w2e,wd_t,3)+SUMIFS(qy_w2,qy_prow,0)', 13: 'SUMIFS(wd_w1e,wd_t,3)+SUMIFS(qy_w1,qy_prow,0)',
        14: 'SUMIFS(wd_he,wd_t,1)+SUMIFS(qy_h,qy_prow,0)+SUMIFS(zd_hf,zd_prow,0,zd_d,"<="&月末日)', 15: 'SUM(zkp_ys)',
        16: f'-SUMIFS(wd_oe,wd_oe,"<0")+MAX(0,-{qo})', 17: f'MAX(0,-{pend})'}
    items = [(f'zk_T{s}', f'=ROUND({f},2)', MONEYF) for s, f in T.items()]
    # counts of lines per section (singles: 1 line when not 0)
    single = {7: f'zk_T7', 14: 'zk_T14', 15: 'zk_T15', 17: 'zk_T17'}
    cnt = {1: 'MAX(zka_cs1)', 2: 'MAX(zkp_cs2)', 3: f'MAX(zkp_cs3)+IF({qo}>0.005,1,0)', 4: 'MAX(zkp_cs4)',
           5: 'MAX(zkb_cs5)+IF(ABS(zk_T5-SUM(zkb_ar))>0.005,1,0)', 6: 'MAX(zkb_cs6)+IF(ABS(zk_T6-SUM(zkb_inv))>0.005,1,0)',
           8: 'MAX(zkp_cs8)', 9: 'MAX(zkp_cs9)', 10: 'MAX(zkp_cs10)', 11: 'MAX(zkp_cs11)',
           12: 'MAX(zkp_cs12)+IF(ABS(SUMIFS(qy_w2,qy_prow,0))>0.005,1,0)', 13: 'MAX(zkd_cs13)', 16: f'MAX(zkp_cs16)+IF({qo}<-0.005,1,0)'}
    for s, n_ in single.items():
        cnt[s] = f'IF(ABS({n_})>0.005,1,0)'
    items += [(f'zk_n{s}', f'={cnt[s]}', '0') for s in range(1, 18)]
    hidden_names(ws, items, 'H', 'I', row0=5)
    ws.column_dimensions['H'].hidden = True
    ws.column_dimensions['I'].hidden = True
    labels = {1: ('资金', '银行、现金、微信'), 2: ('资金', '应收保证金'), 3: ('资金', '其他应收（备用金、借支）'), 4: ('资金', '预付货款'),
              5: ('资金', '应收账款（销售款）'), 6: ('资金', '库存商品'), 7: ('资金', '待查（付出去没分清的）'),
              8: ('负债', '借款'), 9: ('负债', '应付保证金'), 10: ('负债', '应付账款（货款）'), 11: ('负债', '应付账款（商业费用）'),
              12: ('负债', '应付职工薪酬（后勤）'), 13: ('负债', '应付账款（高开返点、提成）'), 14: ('负债', '应返晒单红包'),
              15: ('负债', '预收账款（多付的货款）'), 16: ('负债', '其他应付'), 17: ('负债', '待查（收进来没分清的）')}

    def side(r0, secs, total_label):
        # running ends of the sections (hidden K..)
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
                sec_label = labels[s][1]
                if s == 1:
                    ix = f'IFERROR(MATCH({k_i},zka_cs1,0),1)'
                    c_, d_ = f'INDEX(ac_name,{ix})', f'INDEX(ac_be,{ix})'
                    e_ = '""'
                elif s in (2, 3, 4, 8, 9, 10, 11, 12, 16):
                    ix = f'IFERROR(MATCH({k_i},zkp_cs{s},0),1)'
                    col = {2: 'wd_due', 3: 'wd_oe', 4: 'wd_te', 8: 'wd_le', 9: 'wd_dde', 10: 'wd_te', 11: 'wd_fe', 12: 'wd_w2e',
                           16: 'wd_oe'}[s]
                    neg = s in (10, 16)
                    extra_n = {3: f'IF({k_i}>MAX(zkp_cs3),"（没有对象的）",', 12: f'IF({k_i}>MAX(zkp_cs12),"（没有对象的）",',
                               16: f'IF({k_i}>MAX(zkp_cs16),"（没有对象的）",'}.get(s)
                    extra_v = {3: f'IF({k_i}>MAX(zkp_cs3),{qo},', 12: f'IF({k_i}>MAX(zkp_cs12),SUMIFS(qy_w2,qy_prow,0),',
                               16: f'IF({k_i}>MAX(zkp_cs16),-{qo},'}.get(s)
                    c_ = f'INDEX(wd_name,{ix})'
                    d_ = f'{"-" if neg else ""}INDEX({col},{ix})'
                    if extra_n:
                        c_, d_ = f'{extra_n}{c_})', f'{extra_v}{d_})'
                    e_ = '""'
                elif s in (5, 6):
                    col = 'zkb_ar' if s == 5 else 'zkb_inv'
                    ix = f'IFERROR(MATCH({k_i},zkb_cs{s},0),1)'
                    rest = 'zk_T5-SUM(zkb_ar)' if s == 5 else 'zk_T6-SUM(zkb_inv)'
                    c_ = f'IF({k_i}>MAX(zkb_cs{s}),"{"其他（期初余额、付给商业的款、调整）" if s == 5 else "（尾差、负库存的差额）"}",INDEX(zkb_name,{ix}))'
                    d_ = f'IF({k_i}>MAX(zkb_cs{s}),{rest},INDEX({col},{ix}))'
                    e_ = '""'
                elif s == 13:
                    ix = f'IFERROR(MATCH({k_i},zkd_cs13,0),1)'
                    c_ = f'INDEX(zkd_name,{ix})'
                    d_ = f'INDEX(zkd_amt,{ix})'
                    e_ = f'IF(ABS(INDEX(zkd_hold,{ix}))>0.005,"其中暂扣 "&TEXT(INDEX(zkd_hold,{ix}),"#,##0.00"),"")'
                else:
                    c_ = '""'
                    d_ = f'zk_T{s}'
                    e_ = '""'
                nm_b.append(f'IF({k_i}=1,"{sec_label}","")')
                nm_c.append(c_)
                nm_d.append(d_)
                nm_e.append(e_)
            # the last line says so when the sections have more lines than the list
            ov = (lambda body, msg='""': f'=IF({ends[-1]}>{L_ZK},{msg},{body})') if t_ == L_ZK else (lambda body, msg='': f'={body}')
            more = f'"（还有"&({ends[-1]}-{L_ZK}+1)&"项没列出来，合计照算）"'
            auto(ws, rr, 'A', ov(f'IF(AND({s_i}>0,{k_i}=1,{s_i}=1),"{labels[secs[0]][0]}","")'))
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
    r_a = side(5, [1, 2, 3, 4, 5, 6, 7], '资金合计')
    r_l = side(r_a + 2, [8, 9, 10, 11, 12, 13, 14, 15, 16, 17], '负债合计')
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
           '-SUM(qy_w1)-SUMIFS(xd_net,xd_blk,1)-SUM(qy_w2)-SUM(qy_h)+SUMIFS(qk_amt,qk_ok,1)+SUM(qy_inv)')
    rows = [('开账那天的净资产', f'=ROUND({na0},2)'),
            ('开账以来的利润总额', f'=IF(选k<0,0,SUMIFS(md_profit,md_k,"<="&选k))'),
            ('开账以来的股东投入（－提款）', '=ROUND(SUMIFS(zd_eqf,zd_d,"<="&月末日),2)'),
            ('应有的净资产', f'=D{rc + 1}+D{rc + 2}+D{rc + 3}'),
            ('差额（资产金额－应有的）', f'=ROUND(D{r_na}-D{rc + 4},2)')]
    for j, (lab, f) in enumerate(rows):
        plain(ws, rc + 1 + j, 'B', lab)
        mcell(ws, rc + 1 + j, 'D', f, bold=(j == 4))
    nm('资金状况核对', f"'{ZK}'!$D${rc + 5}")
    nm('资金合计', f"'{ZK}'!$D${r_a}")
    nm('负债合计', f"'{ZK}'!$D${r_l}")
    nm('资产金额', f"'{ZK}'!$D${r_na}")
    widths(ws, {'A': 8, 'B': 26, 'C': 30, 'D': 16, 'E': 26})
    ws.freeze_panes = 'A5'
    PRINT[ZK] = f"'{ZK}'!$A$1:$E${rc + 5}"


# ===================================================================================== 首页
TOC = [(PLS, '营业利润表：本月、本年累计、每个月'), (CB, '成本分析：各事业部、单品的成本、底价、销售、返点、配送费、提成、毛利'),
       (ND, '年度目标：年计划和每个月的完成'), (ZK, '资金状况汇总表：资金、负债、资产金额（月末）'),
       (YSH, '应收汇总：每个客户（商业、业务员）期初、本期、期末、超期、帐龄（起止日期）'), (YSM, '应收明细：一个对象的单子和回款'),
       (WHK, '未回款：还没回款的单子（可以按业务员、客户、商业看）'), (YFH, '应付汇总：厂家货款、商业费用、高开提成、工资、红包'),
       (YFM, '应付明细：一个对象的应付和付款'), (KXS, '客户销售：每个客户每个月、全年的销售额'), (GJX, '供应商进货：每个厂家每个月、全年的来货'),
       (QYX, '区域销售：按区域、客户、业务员、商品、日期查'), (YWC, '业务员查询：一个业务员全年每个月和每一笔'),
       (YWG, '业务员工资：高开返点（暂扣、补发）、提成、底价结算、后勤工资'), (JXC, '进销存：每个商业每个商品的库存、安全库存、盘点差异'),
       (GPF, '过票费用：每个商业每个月的费用测算和费用单'), (FPH, '发票汇总：每个商业的进项、销项、留抵'), (HBH, '红包汇总：每个连锁的应返、已发'),
       (BZJ, '保证金台账：上游、下游'), (RWW, '任务完成：厂家、客户、业务员的任务'), (ZJR, '资金日记账：一个账户的每一笔和余额'),
       (ZJH, '资金汇总：每个账户的收支、按收支类别'), (FYM, '费用明细：营业费用每个月、收支类别每个月'), (SJJ, '数据检查：录入本有问题的行'),
       (SM, '报表说明')]


def build_home(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '=公司名&" 财务报表（"&期间&"）"', 'H')
    note(ws, '黄格子可以选：年份、月份（空＝最后一笔记录的月份），起始日期、截止日期（应收应付、查询、未回款用，空＝今年 1 月 1 日到最后一笔记录）。'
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
                                  ('资金状况核对（应该是 0）', '=资金状况核对')]):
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
    widths(ws, {'A': 24, 'B': 16, 'C': 16, 'D': 14, 'E': 24, 'F': 60, 'G': 10, 'H': 12})
