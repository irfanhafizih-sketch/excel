"""A118 report book (第二版), part a: 首页, 收支明细表 (her old monthly format), 收支年表, 利润表, 资产负债表."""
from openpyxl.styles import Alignment, Font, Border, PatternFill
from openpyxl.formatting.rule import FormulaRule
from rbase118 import *
from ledger118 import M, colof
from ledger118b import md_sum

T = CT
F_BOLD = F_TOTAL


def _w(ws, d):
    widths(ws, d)


# ===================================================================== 利润表
PL_ROWS = [('一、营业收入', 'rev', True), ('　　事故维修（保险）', 'r1', False), ('　　事故维修（自费）', 'r2', False), ('　　保养', 'r3', False),
           ('　　维修', 'r4', False), ('　　其他维修', 'r5', False), ('　　减：销售折让（收款时的优惠）', '-sdisc', False),
           ('　　其他业务收入（洗车、年检、点位、废旧等）', 'oth', False),
           ('　　保险管理费多计提转收入（付多了为负）', 'mfx', False),
           ('二、营业成本', 'cost', True), ('　　配件材料（结算单的成本）', 'parts', False), ('　　补录直接领用', 'direct', False),
           ('　　盘点及其他调整', 'adj', False), ('　　车间人工（工资表）', 'lab1', False), ('　　保险管理费（每个月计提）', 'mfee', False),
           ('　　其他营业成本（外修费、耗材、背车费…）', 'ex2', False), ('　　减：采购优惠（付款时的优惠）', '-pdisc', False),
           ('三、毛利', 'gross', True), ('　　毛利率', '%', False),
           ('四、管理费用（含工资、业务费、房租水电…）', 'admin', False),
           ('五、财务费用（含贷款利息）', 'fin', False), ('六、税金及附加', 'tax', False), ('七、营业利润', 'opp', True),
           ('八、营业外收支（收入为正）', 'nonop', False), ('九、净利润', 'np', True)]


def pl_cell(key, a, b):
    if key.startswith('-'):
        return f'-{md_sum(key[1:], a, b)}'
    return md_sum(key, a, b)


def sheet_lr(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, '=报账套名&"　利润表　"&期间名', 'P')
    note(ws, '权责发生：结算单算收入和成本（应收金额、成本；算在开单日期还是结算日期看录入本【基础资料】①），工资按工资表那个月算，'
             '保险管理费每个月计提、下个月实付跟计提的差额转收入；收修车的钱（收-维修收入、收-维修回款）只冲应收，不算收入。'
             '内账、含税；费用都算管理费用（没有销售费用）。本年累计＝选的那年 1 月到选的月份；后面是那年每个月。', 'P', height=52)
    heads(ws, 3, 'A', ['项目', '本月', '本年累计'] + [f'{m}月' for m in range(1, 13)] + ['开账以来'], height=30)
    _w(ws, {'A': 40, **{CL(c): 13 for c in range(2, 17)}})
    ws.freeze_panes = 'B4'
    for j, (lab, key, bold) in enumerate(PL_ROWS):
        rr = 4 + j
        c = plain(ws, rr, 'A', lab)
        if bold:
            c.font = F_BOLD
        if key == '%':
            gr = 4 + [k for _, k, _ in PL_ROWS].index('gross')
            rv = 4
            for col_ in range(2, 17):
                L_ = CL(col_)
                auto(ws, rr, L_, f'=IF(N({L_}{rv})=0,"",N({L_}{gr})/N({L_}{rv}))', PCTZ)
            continue
        fm = MONEYZ
        cells = [pl_cell(key, '本月序', '本月序'), pl_cell(key, '年起序', '末序')]
        cells += [f'IF(OR(年基序+{m}>末序,年基序+{m}<1),"",{pl_cell(key, f"(年基序+{m})", f"(年基序+{m})")})' for m in range(1, 13)]
        cells += [pl_cell(key, 1, '末序')]
        for k, f in enumerate(cells):
            c = auto(ws, rr, CL(2 + k), '=' + f, fm)
            if bold:
                c.font = F_BOLD
                c.fill = FILL_TOTAL
        ROWS['lr_' + key] = rr
    page(ws, rows='3:3')


# ===================================================================== 资产负债表
def _bs_parts(t):
    """formulas of the 资产负债表 lines at month t (末序 or 年初序)"""
    ac_t = 'ac_acc_t'
    b = {'末序': 'zh_bE', '年初序': 'zh_bY'}[t]
    h = {'末序': 'wl_hE', '年初序': 'wl_hY'}[t]
    o = {'末序': 'wl_oE', '年初序': 'wl_oY'}[t]
    m_ = {'末序': 'wl_mE', '年初序': 'wl_mY'}[t]
    qc = lambda code: f'SUMIFS(qc_amt,qc_ok,1,qc_it,{code})'
    up = lambda rg: upto(rg, t)
    wage = f'(SUMIFS(yg_w0,yg_ok,1)+SUMIFS(gz_cost,{up("gz_mi")})-SUMIFS(zj_wg,{up("zj_mi")}))'
    loans = f'({qc(5)}+SUMIFS(dk_rem0,dk_ok,1,dk_mode_i,2)+SUMIFS(zj_lb,{up("zj_mi")})-SUMIFS(zj_lp,{up("zj_mi")}))'
    tu = f'SUMIFS(zj_tu,{up("zj_mi")})'
    p = {
        'cash': f'SUMIFS({b},{ac_t},"<>2",{ac_t},"<>3")+SUMIFS({b},{ac_t},2,{b},">0")+SUMIFS({b},{ac_t},3,{b},">0")',
        'ar': f'SUMIFS({h},dw_side,1,{h},">0")',
        'pre': f'SUMIFS({h},dw_side,2,{h},">0")',
        'oar': (f'SUMIFS({o},{o},">0")-SUMIFS({m_},{m_},"<0")-SUMIFS(zj_dq,zj_dq,"<0",{up("zj_mi")})+MAX(0,-{tu})+{qc(3)}'
                f'+MAX(0,-{wage})+MAX(0,-{loans})'),
        'dq': f'SUMIFS(zj_dq,{up("zj_mi")})',
        'inv': (f'({qc(1)}+SUMIFS(zj_pj,{up("zj_mi")})+SUMIFS(ys_pj,{up("ys_mi")})+SUMIFS(bl_inv,{up("bl_mi")})'
                f'-SUMIFS(js_cost,{up("js_mi")}))'),
        'fa': f'({qc(2)}+SUMIFS(zj_fa,{up("zj_mi")}))',
        'ap': f'-SUMIFS({h},dw_side,2,{h},"<0")',
        'adv': f'-SUMIFS({h},dw_side,1,{h},"<0")',
        'wage': f'MAX(0,{wage})',
        'oap': (f'-SUMIFS({o},{o},"<0")-SUMIFS({b},{ac_t},2,{b},"<0")-SUMIFS({b},{ac_t},3,{b},"<0")+SUMIFS(zj_dq,zj_dq,">0",{up("zj_mi")})'
                f'+MAX(0,{tu})+{qc(4)}'),
        'mgmt': f'SUMIFS({m_},{m_},">0")',
        'loan': f'MAX(0,{loans})',
        'cap': f'({qc(6)}+SUMIFS(zj_sh,{up("zj_mi")}))',
        'ret': f'(报开账倒算+{md_sum("np", 1, t)})',
    }
    return p


BS_ROWS = [('资产', None, 'h'), ('　　货币资金（对公、现金、微信；个人卡、备用金是正数的）', 'cash', ''), ('　　应收账款（保险公司、挂账单位、客户欠的）', 'ar', ''),
           ('　　预付账款（先付给供应商的）', 'pre', ''), ('　　其他应收款（押金、借出、多付的管理费…）', 'oar', ''),
           ('　　存货（配件：已买还没算进结算单成本的）', 'inv', ''), ('　　固定资产', 'fa', ''), ('资产合计', 'A', 't'),
           ('负债', None, 'h'), ('　　应付账款（欠供应商的）', 'ap', ''), ('　　预收账款（客户、保险先付的）', 'adv', ''),
           ('　　应付职工薪酬（欠的工资、社保）', 'wage', ''), ('　　其他应付款（押金、借入、个人卡和备用金垫的…）', 'oap', ''),
           ('　　保险管理费（计提了还没付的）', 'mgmt', ''), ('　　借款', 'loan', ''), ('负债合计', 'L', 't'),
           ('所有者权益', None, 'h'), ('　　实收资本（含股东往来）', 'cap', ''), ('　　未分配利润（开账倒算＋开账以来的利润）', 'ret', ''),
           ('所有者权益合计', 'E', 't'), ('负债和所有者权益合计', 'LE', 't'), ('核对（0 才对）', 'CHK', 't'),
           ('', None, ''), ('其中：分不了类的钱（待查：类别、往来单位没选对；正＝其他应付，负＝其他应收）', 'dq', 'n'),
           ('其中：内部调账没配平（只记了一边）', 'TU', 'n')]


def sheet_zc(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, '=报账套名&"　资产负债表　"&期间名&"月末"', 'C')
    note(ws, '每一行都从录入本算：应收、应付按每个单位分正负（预收、预付），个人卡和备用金是负数的算其他应付（公司欠他），保险管理费是计提了还没付给'
             '保险公司的，存货是买了还没算进结算单成本的配件，未分配利润＝开账那天倒算＋开账以来的利润。最后一行核对要是 0。'
             '年初＝选的那年 1 月 1 日（开账那年＝开账那天）。', 'C', height=64)
    heads(ws, 3, 'A', ['项目', '月末', '年初'])
    _w(ws, {'A': 58, 'B': 16, 'C': 16})
    pe, py = _bs_parts('末序'), _bs_parts('年初序')
    rows = {}
    for j, (lab, key, kind) in enumerate(BS_ROWS):
        rr = 4 + j
        rows[key] = rr
        c = plain(ws, rr, 'A', lab or None)
        if kind in ('h', 't'):
            c.font = F_BOLD
        if key is None:
            continue
        for col_, p in (('B', pe), ('C', py)):
            if key in p:
                f = f'=ROUND({p[key]},2)'
            elif key == 'A':
                f = f'=SUM({col_}{rows["cash"]}:{col_}{rows["fa"]})'
            elif key == 'L':
                f = f'=SUM({col_}{rows["ap"]}:{col_}{rows["loan"]})'
            elif key == 'E':
                f = f'=SUM({col_}{rows["cap"]}:{col_}{rows["ret"]})'
            elif key == 'LE':
                f = f'={col_}{rows["L"]}+{col_}{rows["E"]}'
            elif key == 'CHK':
                f = f'=ROUND({col_}{rows["A"]}-{col_}{rows["LE"]},2)'
            elif key == 'TU':
                t = '末序' if col_ == 'B' else '年初序'
                f = f'=ROUND(SUMIFS(zj_tu,{upto("zj_mi", t)}),2)'
            c = auto(ws, rr, col_, f, MONEYZ)
            if kind == 't':
                c.font, c.fill = F_BOLD, FILL_TOTAL
    cf_bad(ws, f'B{rows["CHK"]}:C{rows["CHK"]}', f'ABS(B{rows["CHK"]})>0.005')
    ROWS['zc'] = rows
    page(ws, landscape=False, rows='3:3')


# ===================================================================== 收支明细表（照原来的格式）
FONT_HEADW = Font(name=FONT, size=10, bold=True, color='FFFFFFFF')


def _seg_rules(ws, rng_, seg_col, r0, rules):
    """conditional formats of a dynamic block: one range, several rules (LibreOffice uses only the first range of a cell)"""
    for cond, kw in rules:
        ws.conditional_formatting.add(rng_, FormulaRule(formula=[cond], **kw))


def sheet_sz(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, '=选年&"年"&选月&"月收支出明细表"', 'J')
    note(ws, '收付实现（钱进出多少），照原来的「收支出明细表」：每个收支类别这个月的收入、支出（支出显示负数），合计按大类（收入、营业外、支出连应付、内部调账）；'
             '右边每个账户上个月底的余额和这个月记到最后的结余，月初结余＋本月收支合计＝月末结余（内部调账一转一收抵掉）。下面是这个月的每一笔流水'
             '（结余合计＝所有账户）。收支类别放哪一行、顺序在录入本【收支类别】右边改。', 'J', height=54)
    heads(ws, 3, 'A', ['', '收支类别名称', '收入', '支出', '合计'], height=24)
    heads(ws, 3, 'G', ['账户名称', '月初余额', '本月结余'], height=24)
    ws['H3'] = '="至"&TEXT(月初日-1,"m月d日")&"余额"'
    ws['I3'] = '=IF(月末日>=报最后日,"今日结余（记到"&TEXT(报最后日,"m月d日")&"）","至"&TEXT(月末日,"m月d日")&"结余")'
    _w(ws, {'A': 16, 'B': 24, 'C': 15, 'D': 14, 'E': 14, 'F': 14, 'G': 16, 'H': 16, 'I': 18, 'J': 14})
    ws.freeze_panes = 'A4'
    r0 = 4
    NR = N_LN + 6 + N_MLIST
    r1 = r0 + NR - 1
    # 隐藏的：行数、账户数、流水从第几行起
    hc = 'Q'
    helper(ws, 4, hc, '=MAX(0,MAX(ln_cum))', INT)                     # 几行收支类别
    helper(ws, 5, hc, '=MAX(0,MAX(zh_ac))', INT)                      # 几个账户
    helper(ws, 6, hc, f'=MAX($Q$4+5,$Q$5+4)', INT)                    # 流水表头在第几行（相对）
    helper(ws, 7, hc, f'=MIN({N_MLIST},MAX(0,MAX(zj_mlc)))', INT)     # 这个月几笔
    helper(ws, 8, hc, '=SUMIFS(zj_rin,zj_mi,本月序)-SUMIFS(zj_rout,zj_mi,本月序)', MONEY)   # 本月收支合计
    helper(ws, 9, hc, f'={r0 - 1}+$Q$6+$Q$7', INT)                   # 印到第几行
    nl, na, st, nm_, tot = '$Q$4', '$Q$5', '$Q$6', '$Q$7', '$Q$8'
    blocks = ','.join(f'"{b}"' for b in LINE_BLOCKS)
    zi = lambda k, j, txt=False: f'INDEX(zj_{k},{j})' + ('&""' if txt else '')
    for k in range(1, NR + 1):
        rr = r0 + k - 1
        seg = (f'=IF({k}<={nl},1,IF({k}={nl}+1,2,IF({k}={nl}+2,3,IF({k}={nl}+3,4,IF({k}={st},5,'
               f'IF(AND({k}>{st},{k}-{st}<={nm_}),6,0))))))')
        helper(ws, rr, 'L', seg, INT)
        helper(ws, rr, 'M', f'=IF($L{rr}=1,IFERROR(MATCH({k},ln_cum,0),0),0)', INT)
        helper(ws, rr, 'N', f'=IF($M{rr}>0,MAX(1,N(INDEX(ln_bc,$M{rr}))),0)', INT)
        helper(ws, rr, 'O', f'=IF($N{rr}>0,CHOOSE($N{rr},1,2,3,3,5,6),0)', INT)
        helper(ws, rr, 'P', f'=IF($L{rr}=6,IFERROR(MATCH({k}-{st},zj_mlc,0),0),0)', INT)
        helper(ws, rr, 'K', f'=IF({k}<={na},IFERROR(MATCH({k},zh_ac,0),0),0)', INT)
        L, li, blk, grp, j, ai = f'$L{rr}', f'$M{rr}', f'$N{rr}', f'$O{rr}', f'$P{rr}', f'$K{rr}'
        prevb = f'N($N{rr - 1})' if k > 1 else '0'
        prevg = f'N($O{rr - 1})' if k > 1 else '0'
        gsum = (f'SUMIFS($C${r0}:$C${r1},$O${r0}:$O${r1},{grp})+SUMIFS($D${r0}:$D${r1},$O${r0}:$O${r1},{grp})')
        rin = lambda ln: f'SUMIFS(zj_rin,zj_ln,{ln},zj_mi,本月序)'
        rout = lambda ln: f'-SUMIFS(zj_rout,zj_ln,{ln},zj_mi,本月序)'
        cells = {
            'A': (f'=CHOOSE({L}+1,"",IF({blk}<>{prevb},CHOOSE({blk},{blocks}),""),"","","","日期",'
                  f'TEXT({zi("du", j)},"yyyy年m月d日"))', GEN),
            'B': (f'=CHOOSE({L}+1,"",INDEX(ln_name,MAX(1,{li}))&"","没分行的类别","本月收支合计","月初 → 月末结余","内容",'
                  f'{zi("memo", j, True)})', GEN),
            'C': (f'=CHOOSE({L}+1,"",{rin(li)},{rin(0)},SUMIFS($C${r0}:$C${r1},$L${r0}:$L${r1},"<=2",$L${r0}:$L${r1},">=1"),SUM(zh_bP),'
                  f'"收支类别名称",{zi("cat", j, True)})', MONEYZ),
            'D': (f'=CHOOSE({L}+1,"",{rout(li)},{rout(0)},SUMIFS($D${r0}:$D${r1},$L${r0}:$L${r1},"<=2",$L${r0}:$L${r1},">=1"),"",'
                  f'"收入",IF({zi("inc", j)}=0,"",{zi("inc", j)}))', MONEYZ),
            'E': (f'=CHOOSE({L}+1,"",IF({grp}<>{prevg},{gsum},""),C{rr}+D{rr},C{rr}+D{rr},SUM(zh_bE),"支出",'
                  f'IF({zi("outp", j)}=0,"",-{zi("outp", j)}))', MONEYZ),
            'F': (f'=IF({L}=5,"结余合计",IF({L}=6,{zi("tsum", j)},""))', MONEY),
            'G': (f'=IF({k}<={na},INDEX(ac_name,MAX(1,{ai}))&"",IF({k}={na}+1,"合计",IF({k}={na}+2,"核对（0 才对）",'
                  f'IF({L}=5,"收支付账户",IF({L}=6,{zi("acct", j, True)},"")))))', GEN),
            'H': (f'=IF({k}<={na},INDEX(zh_bP,MAX(1,{ai})),IF({k}={na}+1,SUM(zh_bP),IF({L}=5,"备注",IF({L}=6,{zi("note", j, True)},""))))',
                  MONEY),
            'I': (f'=IF({k}<={na},INDEX(zh_bE,MAX(1,{ai})),IF({k}={na}+1,SUM(zh_bE),IF({k}={na}+2,ROUND(SUM(zh_bP)+{tot}-SUM(zh_bE),2),'
                  f'IF({L}=5,"往来单位",IF({L}=6,{zi("party", j, True)},"")))))', MONEY),
            'J': (f'=IF({L}=5,"车牌",IF({L}=6,{zi("ref", j, True)},""))', GEN),
        }
        for c_, (f, fm) in cells.items():
            c = ws[f'{c_}{rr}']
            c.value = f
            c.number_format = fm
            c.font = F_AUTO
    for c_ in 'KLMNOPQ':
        ws.column_dimensions[c_].hidden = True
    bold_w = Font(name=FONT, size=10, bold=True, color='FFFFFFFF')
    bold = Font(name=FONT, size=10, bold=True)
    for rng_, rules in ((f'A{r0}:E{r1}', [(f'OR($L{r0}=3,$L{r0}=4)', dict(fill=FILL_TOTAL, font=bold, border=BORDER)),
                                            (f'OR($L{r0}=1,$L{r0}=2)', dict(border=BORDER)),
                                            (f'$L{r0}=5', dict(fill=FILL_HEAD, font=bold_w, border=BORDER)),
                                            (f'$L{r0}=6', dict(border=BORDER))]),
                        (f'F{r0}:F{r1}', [(f'$L{r0}=5', dict(fill=FILL_HEAD, font=bold_w, border=BORDER)), (f'$L{r0}=6', dict(border=BORDER))]),
                        (f'G{r0}:I{r1}', [(f'ROW()-{r0 - 1}=$Q$5+1', dict(fill=FILL_TOTAL, font=bold, border=BORDER)),
                                            (f'ROW()-{r0 - 1}<=$Q$5+2', dict(border=BORDER)),
                                            (f'$L{r0}=5', dict(fill=FILL_HEAD, font=bold_w, border=BORDER)),
                                            (f'$L{r0}=6', dict(border=BORDER))]),
                        (f'J{r0}:J{r1}', [(f'$L{r0}=5', dict(fill=FILL_HEAD, font=bold_w, border=BORDER)), (f'$L{r0}=6', dict(border=BORDER))])):
        _seg_rules(ws, rng_, 'L', r0, rules)
    ws.conditional_formatting.add(f'I{r0}:I{r1}', FormulaRule(formula=[f'AND(ROW()-{r0 - 1}=$Q$5+2,ABS(N(I{r0}))>0.005)'],
                                                             fill=BAD_FILL, font=BAD_FONT))
    ROWS['sz'] = dict(r0=r0, r1=r1)
    page(ws, landscape=False, rows='3:3', area=f"'{ws.title}'!$A$1:INDEX('{ws.title}'!$J$1:$J${r1},'{ws.title}'!$Q$9)")


# ===================================================================== 收支年表
def sheet_sn(ws):
    ws.sheet_properties.tabColor = TAB_BLUE
    title(ws, '=选年&"年收支年表（收付实现，每个月：收入－支出）"', 'O')
    note(ws, '每一行＝收支明细表的一行那个月的收入加支出（支出是负数）；下面是每个月的收支合计、月初和月末所有账户的结余。还没到的月份空着。', 'O', height=30)
    heads(ws, 3, 'A', ['', '收支类别名称'] + [f'{m}月' for m in range(1, 13)] + ['全年'], height=24)
    _w(ws, {'A': 10, 'B': 22, **{CL(c): 12 for c in range(3, 16)}})
    ws.freeze_panes = 'C4'
    r0 = 4
    NR = N_LN + 5
    r1 = r0 + NR - 1
    helper(ws, 2, 'Q', '=MAX(0,MAX(ln_cum))', INT)
    nl = '$Q$2'
    blocks = ','.join(f'"{b}"' for b in LINE_BLOCKS)
    for k in range(1, NR + 1):
        rr = r0 + k - 1
        helper(ws, rr, 'R', f'=IF({k}<={nl},1,IF({k}={nl}+1,2,IF({k}={nl}+2,3,IF({k}={nl}+3,4,IF({k}={nl}+4,5,0)))))', INT)
        helper(ws, rr, 'S', f'=IF($R{rr}=1,IFERROR(MATCH({k},ln_cum,0),0),0)', INT)
        helper(ws, rr, 'T', f'=IF($S{rr}>0,MAX(1,N(INDEX(ln_bc,$S{rr}))),0)', INT)
        L, li, blk = f'$R{rr}', f'$S{rr}', f'$T{rr}'
        prevb = f'N($T{rr - 1})' if k > 1 else '0'
        auto(ws, rr, 'A', f'=IF({L}=1,IF({blk}<>{prevb},CHOOSE({blk},{blocks}),""),"")')
        auto(ws, rr, 'B', (f'=CHOOSE({L}+1,"",INDEX(ln_name,MAX(1,{li}))&"","没分行的类别","本月收支合计","月初结余（所有账户）",'
                           f'"月末结余（所有账户）")'))
        for m in range(1, 13):
            mi = f'(年基序+{m})'
            prev = 'zh_bY' if m == 1 else f'zh_b{m - 1}'
            net = lambda ln: f'SUMIFS(zj_rin,zj_ln,{ln},zj_mi,{mi})-SUMIFS(zj_rout,zj_ln,{ln},zj_mi,{mi})'
            f = (f'=IF(OR({L}=0,{mi}>末序,{mi}<1),"",CHOOSE({L},{net(li)},{net(0)},SUMIFS(zj_rin,zj_mi,{mi})-SUMIFS(zj_rout,zj_mi,{mi}),'
                 f'SUM({prev}),SUM(zh_b{m})))')
            auto(ws, rr, CL(2 + m), f, MONEYZ)
        auto(ws, rr, 'O', f'=CHOOSE({L}+1,"",SUM(C{rr}:N{rr}),SUM(C{rr}:N{rr}),SUM(C{rr}:N{rr}),SUM(zh_bY),SUM(zh_bE))', MONEYZ)
        for c_ in ('A', 'B', 'O'):
            ws[f'{c_}{rr}'].border = Border()
        for m in range(1, 13):
            ws.cell(rr, 2 + m).border = Border()
        for c_ in ('A', 'B') + tuple(CL(2 + m) for m in range(1, 14)):
            ws[f'{c_}{rr}'].fill = PatternFill()
    for c_ in 'QRST':
        ws.column_dimensions[c_].hidden = True
    bold = Font(name=FONT, size=10, bold=True)
    ws.conditional_formatting.add(f'A{r0}:O{r1}', FormulaRule(formula=[f'$R{r0}>=3'], fill=FILL_TOTAL, font=bold, border=BORDER))
    ws.conditional_formatting.add(f'A{r0}:O{r1}', FormulaRule(formula=[f'OR($R{r0}=1,$R{r0}=2)'], border=BORDER))
    helper(ws, 3, 'Q', f'={r0 - 1}+$Q$2+4', INT)
    ROWS['sn'] = dict(r0=r0, r1=r1)
    page(ws, rows='3:3', area=f"'{ws.title}'!$A$1:INDEX('{ws.title}'!$O$1:$O${r1},'{ws.title}'!$Q$3)")


# ===================================================================== 首页
def sheet_home(ws):
    ws.sheet_properties.tabColor = TAB_NAVY
    title(ws, '=报账套名&"　汽修财务报表"', 'H')
    note(ws, '选年、月（空着＝最后记账的那个月），每张报表都跟着变。录入本（A118-1）要跟这本放在同一个文件夹；先保存录入本，再打开这本选「更新」。',
         'H', height=30)
    label(ws, 'A4', '年')
    sel(ws, 'B4', INT)
    label(ws, 'C4', '月')
    sel(ws, 'D4', INT)
    ws.merge_cells('E4:H4')
    c = ws['E4']
    c.value = '="　现在看："&期间名&"（空着＝最后记账的那个月）"'
    c.font = F_SECTION
    _w(ws, {'A': 40, 'B': 16, 'C': 16, 'D': 16, 'E': 4, 'F': 40, 'G': 12, 'H': 14})
    section(ws, 6, '① 本月、本年')
    heads(ws, 7, 'A', ['', '本月', '本年累计'])
    kpis = [('维修台次（结算单计入的）', 'cnt', CNT), ('维修产值（结算单应收金额）', 'PROD', MONEYZ), ('营业收入', 'rev', MONEYZ),
            ('毛利', 'gross', MONEYZ), ('毛利率', '%', PCTZ), ('净利润', 'np', MONEYZ), ('收修车的钱（收-维修收入＋回款）', 'cash', MONEYZ),
            ('接车人应提成（结算单）', 'comm', MONEYZ), ('保险管理费计提', 'mfee', MONEYZ)]
    for j, (lab, key, fm) in enumerate(kpis):
        rr = 8 + j
        plain(ws, rr, 'A', lab)
        for col_, (a, b) in (('B', ('本月序', '本月序')), ('C', ('年起序', '末序'))):
            if key == 'PROD':
                f = '+'.join(md_sum(f'r{t}', a, b) for t in range(1, 6))
            elif key == '%':
                f = f'IF(N({col_}{8 + 2})=0,"",N({col_}{8 + 3})/N({col_}{8 + 2}))'
            else:
                f = md_sum(key, a, b)
            auto(ws, rr, col_, '=' + f, fm)
    ROWS['home_kpi'] = {key: 8 + j for j, (_, key, _) in enumerate(kpis)}
    r2 = 8 + len(kpis) + 1
    ROWS['home_bal'] = r2 + 1
    section(ws, r2, '② 月末余额')
    zc_row = lambda k: 4 + [x for _, x, _ in BS_ROWS].index(k)
    bal = [('资金结余合计（所有账户，备用金是负数的照算）', '=SUM(zh_bE)'),
           ('应收账款：保险公司', '=SUMIFS(wl_hE,dw_type_i,3,wl_hE,">0")'),
           ('应收账款：挂账单位', '=SUMIFS(wl_hE,dw_type_i,2,wl_hE,">0")'),
           ('应收账款：客户、散客、挂靠修理厂', '=SUMIFS(wl_hE,dw_side,1,dw_type_i,"<>2",dw_type_i,"<>3",wl_hE,">0")'),
           ('保险管理费计提了还没付的', '=SUMIFS(wl_mE,wl_mE,">0")'),
           ('应付账款（欠供应商）', '=-SUMIFS(wl_hE,dw_side,2,wl_hE,"<0")'),
           ('应付工资', f"='{ZC}'!B{zc_row('wage')}"),
           ('配件（已买还没算进结算单成本的）', f"='{ZC}'!B{zc_row('inv')}"),
           ('销项：已收钱还没开票的（开账以来）', '=SUMIFS(wl_xgap,wl_xgap,">0")'),
           ('进项：已付钱还没收票的（开账以来）', '=SUMIFS(wl_jgap,wl_jgap,">0")')]
    for j, (lab, f) in enumerate(bal):
        rr = r2 + 1 + j
        plain(ws, rr, 'A', lab)
        auto(ws, rr, 'B', f, MONEYZ)
    # ③ 要处理的
    section(ws, 6, '③ 要处理的', 'F')
    heads(ws, 7, 'F', ['录入本的表', '红字', '注意'])
    for i, s_ in enumerate(COUNT_SHEETS):
        rr = 8 + i
        plain(ws, rr, 'F', s_)
        auto(ws, rr, 'G', f'=INDEX(红字数,{i + 1})', CNT)
        auto(ws, rr, 'H', f'=INDEX(注意数,{i + 1})', CNT)
        cf_bad(ws, f'G{rr}', f'G{rr}>0')
        cf_remind(ws, f'H{rr}', f'H{rr}>0')
    rc = 8 + len(COUNT_SHEETS) + 1
    heads(ws, rc, 'F', ['检查', '数', '金额'])
    zc_chk = zc_row('CHK')
    mo = 'js_ok,1,js_mi,本月序'
    checks = [('资产负债表核对（0 才对）', '', f"='{ZC}'!B{zc_chk}"),
              ('收支明细表核对（0 才对）', '', f"=ROUND(SUM(zh_bP)+'{SZ}'!$Q$8-SUM(zh_bE),2)"),
              ('内部调账没配平（只记了一边）', f'=COUNTIFS(zj_tu,"<>0",zj_mi,">=1",zj_mi,"<="&末序)', '=SUMIFS(zj_tu,zj_mi,">=1",zj_mi,"<="&末序)'),
              ('分不了类的钱（待查）', f'=COUNTIFS(zj_dq,"<>0",zj_mi,">=1",zj_mi,"<="&末序)', '=SUMIFS(zj_dq,zj_mi,">=1",zj_mi,"<="&末序)'),
              ('保险管理费：上月计提了、本月没付（全转收入）',
               '=IF(本月序>报最后月序,0,COUNTIFS(gl_m,本月序,gl_u,">0",gl_Lp,">0",gl_P,0))',
               '=IF(本月序>报最后月序,0,SUMIFS(gl_Lp,gl_m,本月序,gl_u,">0",gl_Lp,">0",gl_P,0))'),
              ('本月结算单没写接车人（不算提成）', f'=COUNTIFS({mo},js_e1,0)', f'=SUMIFS(js_amt,{mo},js_e1,0)'),
              ('本月结算单接车人不在员工表', f'=COUNTIFS({mo},js_e1,"<0")+COUNTIFS({mo},js_e1,">0",js_e2,"<0")', ''),
              ('配件是负数（结算单成本比买的多：期初、进货没记全？）', '', f"=MIN(0,'{ZC}'!B{zc_row('inv')})"),
              ('散客月末还欠（散客一般当天收清）', '', '=IF(报散客序>0,INDEX(wl_hE,报散客序),0)'),
              ('收钱填了车牌、对不上结算单（记给散客）', '=COUNTIFS(zj_nx,1,zj_mi,">=1",zj_mi,"<="&末序)',
               '=SUMIFS(zj_net,zj_nx,1,zj_mi,">=1",zj_mi,"<="&末序)'),
              ('保险公司超过 ' + str(N_INS) + ' 家（管理费只算前面的）', f'=MAX(0,wl_insc_n-{N_INS})', '')]
    for j, (lab, fn, fa) in enumerate(checks):
        rr = rc + 1 + j
        plain(ws, rr, 'F', lab)
        if fn:
            auto(ws, rr, 'G', fn, CNT)
        if fa:
            auto(ws, rr, 'H', fa, MONEYZ)
            cf_bad(ws, f'H{rr}', f'ABS(N(H{rr}))>0.005') if j < 2 else cf_remind(ws, f'H{rr}', f'ABS(N(H{rr}))>0.005')
        if fn:
            cf_remind(ws, f'G{rr}', f'N(G{rr})>0')
    ROWS['home_checks'] = rc + 1
    # ④ 报表目录
    rd = max(r2 + len(bal) + 2, rc + len(checks) + 2)
    section(ws, rd, '④ 报表目录')
    docs = [(SZ, '照原来的收支出明细表：每个收支类别、每个账户，下面是这个月的流水'),
            (ZR, '选一天：每个账户的收入、支出、余额，那天的每一笔；那个月每天的余额'),
            (SN, '每个月的收支、月初月末资金'), (LR, '营业收入（按业务类型）、成本、费用、利润'), (ZC, '资产、负债、未分配利润'),
            (JY, '保险和自费、保养、维修：台次、产值、毛利、回款，月度趋势和图表'),
            (DC, '每辆车修了几次、收入、成本、提成、管理费、单车利润；选一辆车看明细'),
            (HK, '每张结算单收了多少、还欠多少'), (YSR, '每个客户、保险公司、挂账单位欠多少、账龄'),
            (KD, '选一个单位、一段日期：结算单、收款、逐笔余额'), (YF, '每个供应商欠多少'),
            (GDZ, '选一个供应商、一段日期：配件月结、付款、逐笔余额'), (WJ, '押金、借出借入，借款（贷款台账）'),
            (GL, '每家保险公司每个月计提、实付、差额转收入、还要付的'), (TC, '每个接车人的提成、扣的返点施救费，每张单'),
            (GZH, '每个人的工资、已发、还欠'), (FP, '每个单位收了多少、开了多少票；每一笔收款开票没有'),
            (FYM, '每个收支类别每个月'), (ZJH, '每个账户的收支、转账、余额'), (KCB, '买的配件、结算单成本、盘点、月末'), (SM, '这本报表怎么看')]
    for j, (sh, d) in enumerate(docs):
        rr = rd + 1 + j
        jump(ws, rr, 'A', sh, f"'{sh}'!A1")
        ws.merge_cells(f'B{rr}:H{rr}')
        plain(ws, rr, 'B', d)
    page(ws, landscape=False)
