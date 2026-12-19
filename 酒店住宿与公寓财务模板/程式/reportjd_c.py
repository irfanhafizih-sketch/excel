"""Report book, part C (酒店公寓): 科目余额表, 凭证列表, 记账凭证, 使用说明."""
from openpyxl.styles import Alignment, PatternFill, Font
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from rbasejd import *
from ledgerjd3 import SRC_T, SYS_T, N_VL, COLS as PZC, memo_f, kname, kcode
import guidejd

NC = 60 if SMALL else 120  # 一张凭证最多列几行分录（确认住宿收入那张：这个月有房费的客人、渠道各一行；超过的标题有提示，合计是全部的）


# ===================================================================== 科目余额表
def build_kmb(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    last = 'J'
    top(ws, '科目余额表', last, '首页选的月份：每个科目月初余额、本月借方贷方、本年（1 月到选的月份）借方贷方、月末余额。资金账户的科目下面列每个账户。'
                              '损益类科目月底结转到本年利润，月初、月末余额是 0；12 月底本年利润、股东取款转到未分配利润。借方合计要等于贷方合计。',
        note_h=44)
    ws['A3'] = '=报账套名&"　"&期间名'
    ws['A3'].font = F_TOTAL
    x = 5
    heads(ws, x, 'A', ['科目代码', '科目名称', '月初借方', '月初贷方', '本月借方', '本月贷方', '本年借方', '本年贷方', '月末借方', '月末贷方'],
          height=30)
    tr_ = x + 1
    r0 = tr_ + 1
    acc_kinds = {'cash': [1], 'bank': [2], 'ocash': [3, 4, 5, 6]}
    # 隐藏的 N 栏：每个一级科目一行，资金科目下面每个账户一行（这个账户是这一类的才有键）；键＝科目序×1000＋账户序
    cands = []
    for i, (k, code, name, aux, side) in enumerate(KM):
        cands.append((i + 1, 0, None))
        if k in acc_kinds:
            cands += [(i + 1, a, acc_kinds[k]) for a in range(1, N_ACC + 1)]
    for j, (ki, a, kinds) in enumerate(cands):
        y = r0 + j
        if a == 0:
            helper(ws, y, 'N', ki * 1000, INT)
        else:
            ok = f'AND(INDEX(ac_ok,{a})=1,OR({",".join(f"INDEX(ac_t,{a})={t_}" for t_ in kinds)}))'
            helper(ws, y, 'N', f'=IF({ok},{ki * 1000 + a},"")', INT)
    sk = f'$N${r0}:$N${r0 + len(cands) - 1}'
    # 看得到的：按键从小到大一行接一行（一级科目、它下面有的账户），没有空的账户行
    n_rows = len(KM) + N_ACC
    r1 = r0 + n_rows - 1
    for j in range(n_rows):
        y = r0 + j
        helper(ws, y, 'L', f'=IFERROR(SMALL({sk},{j + 1}),0)', INT)
        helper(ws, y, 'M', f'=IF(L{y}=0,-1,L{y}-INT(L{y}/1000)*1000)', INT)
        ki, a = f'INT($L{y}/1000)', f'$M{y}'
        mk = lambda col_: f'INDEX(kmd_{col_},{ki})'
        za = lambda col_: f'INDEX(zh_{col_},{a})'
        pick = lambda main, sub: f'=IF({a}<0,"",IF({a}=0,{main},{sub}))'
        cells = [('A', pick(f'INDEX(kmc_code,{ki})&""', f'"　"&INDEX(kmc_code,{ki})&""'), GEN),
                 ('B', pick(f'INDEX(kmc_name,{ki})&""', f'"　　"&INDEX(ac_name,{a})&""'), GEN),
                 ('C', pick(f'MAX(0,{mk("b_m0")})', f'MAX(0,{za("b_m0")})'), MONEYB),
                 ('D', pick(f'MAX(0,-{mk("b_m0")})', f'MAX(0,-{za("b_m0")})'), MONEYB),
                 ('E', pick(mk('dm'), za('im')), MONEYB), ('F', pick(mk('cm'), za('om')), MONEYB),
                 ('G', pick(mk('dy'), za('iy')), MONEYB), ('H', pick(mk('cy'), za('oy')), MONEYB),
                 ('I', pick(f'MAX(0,{mk("b_m1")})', f'MAX(0,{za("b_m1")})'), MONEYB),
                 ('J', pick(f'MAX(0,-{mk("b_m1")})', f'MAX(0,-{za("b_m1")})'), MONEYB)]
        for c_, f, fmt in cells:
            cell = ws[f'{c_}{y}']
            cell.value = f
            cell.number_format = fmt
            cell.font = F_PLAIN if c_ in 'AB' else F_AUTO
    # 一级科目粗体、账户行普通字；有内容的行画框（两条规则不会同时成立：LibreOffice 一格只套一条）
    ws.conditional_formatting.add(f'A{r0}:J{r1}', FormulaRule(formula=[f'$M{r0}=0'], border=BORDER, font=Font(bold=True)))
    ws.conditional_formatting.add(f'A{r0}:J{r1}', FormulaRule(formula=[f'$M{r0}>0'], border=BORDER, font=Font(color='FF595959')))
    r = r1 + 1
    ws.column_dimensions['M'].hidden = True
    ws.column_dimensions['N'].hidden = True
    ws.column_dimensions['L'].hidden = True
    plain(ws, tr_, 'A', '合计（一级科目）')
    ws.cell(tr_, 1).font = F_TOTAL
    ws.merge_cells(f'A{tr_}:B{tr_}')
    for c_ in 'CDEFGHIJ':
        total(ws, tr_, c_, f'=SUMIFS({c_}{r0}:{c_}{r1},$M${r0}:$M${r1},0)', MONEY)
    ws['A4'] = '借贷平衡（月末借方－贷方，0 才对）：'
    ws['A4'].font = F_TOTAL
    total(ws, 4, 'E', f'=ROUND(I{tr_}-J{tr_},2)', MONEY)
    ws['F4'] = f'=IF(AND(ABS(E4)<0.005,ABS(C{tr_}-D{tr_})<0.005,ABS(E{tr_}-F{tr_})<0.005,ABS(G{tr_}-H{tr_})<0.005),"✓ 平衡","✗ 不平")'
    ws['F4'].font = F_WARN
    ROWS['kmb_chk'] = f"'{ws.title}'!$E$4"
    widths(ws, {'A': 10, 'B': 30, **{c_: 15 for c_ in 'CDEFGHIJ'}})
    ws.freeze_panes = 'C6'
    page(ws, True, '5:5', f"'{ws.title}'!$A$1:${last}${r - 1}")


# ===================================================================== 凭证列表
def build_pzl(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    last = 'G'
    top(ws, '凭证列表', last, '首页选的那个月所有的凭证：记账凭证（资金台账每一行，记-001 起）在前，后面是转账凭证（资产增加、资产处置、费用登记、'
                            '往来调整、计提工资、手工凭证，月底的确认住宿收入、渠道佣金、确认公寓租金、计提折旧、待摊费用摊销、结转损益，12 月年末结转）。'
                            '【记账凭证】选凭证号看分录。', note_h=44)
    ws['A3'] = '=报账套名&"　"&期间名&"　记账凭证 "&pz_nji&" 张，转账凭证 "&pz_nzh&" 张"'
    ws['A3'].font = F_TOTAL
    ws['D3'] = '借贷不平的凭证：'
    ws['D3'].font = F_TOTAL
    ws['D3'].alignment = Alignment(horizontal='right')
    total(ws, 3, 'E', '=SUMPRODUCT((pzh_act=1)*(ABS(pzh_dr-pzh_cr)>0.005))', CNT)
    ROWS['pzl_bad'] = f"'{ws.title}'!$E$3"
    x = 4
    heads(ws, x, 'A', ['凭证号', '日期', '类型', '摘要', '借方金额', '贷方金额', '平不平'], height=24)
    r0 = x + 1
    Hc = PZC
    for h in range(1, N_VL + 1):
        y = r0 + h - 1
        hx = 2 + h          # 凭证底稿的行
        p = lambda k: f"'{PZD}'!${Hc[k]}${hx}"
        on = f'{p("act")}=0'
        tnames = ','.join(f'"{n}"' for n in [t[3] for t in SRC_T] + SYS_T)
        row_ = [('A', f'=IF({on},"",{p("vno")})', GEN), ('B', f'=IF({on},"",{p("dt")})', DATE),
                ('C', f'=IF({on},"",IF({p("zi")}=1,"记账",CHOOSE({p("T")},{tnames})))', GEN),
                ('D', f'=IF({on},"",{memo_f(p("T"), p("j"), p("zi"))})', GEN), ('E', f'=IF({on},"",{p("dr")})', MONEY),
                ('F', f'=IF({on},"",{p("cr")})', MONEY), ('G', f'=IF({on},"",IF(ABS({p("dr")}-{p("cr")})<0.005,"✓","✗ 不平"))', GEN)]
        for col_, f, fmt in row_:
            c = auto(ws, y, col_, f, fmt)
            c.fill = PatternFill(fill_type=None)
            c.border = NO_BORDER
    lined(ws, 'A', r0, r0 + N_VL - 1, 'A', 'G')
    cf_bad(ws, f'G{r0}:G{r0 + N_VL - 1}', f'LEFT(G{r0},1)="✗"')
    ws[f'H{x}'] = f'=IF(pz_nji+pz_nzh>{N_VL},"这个月有 "&(pz_nji+pz_nzh)&" 张，只列了前 {N_VL} 张","")'
    ws[f'H{x}'].font = F_WARN
    ROWS['pzl'] = r0
    widths(ws, {'A': 9, 'B': 12, 'C': 10, 'D': 50, 'E': 14, 'F': 14, 'G': 8, 'H': 30})
    ws.freeze_panes = 'A5'
    page(ws, False, '4:4', f"'{ws.title}'!$A$1:${last}${r0 + N_VL - 1}")


# ===================================================================== 记账凭证
def build_pz(ws):
    ws.sheet_properties.tabColor = TAB_PURPLE
    last = 'F'
    title(ws, '记 账 凭 证', last)
    ws['A2'] = '=报账套名'
    ws['A2'].font = F_TOTAL
    label(ws, 'A3', '凭证号（空＝本月第一张）')
    sel(ws, 'B3')
    dv = DataValidation(type='list', formula1=f"=pzh_vno", allow_blank=True)
    ws.add_data_validation(dv)
    dv.add('B3')
    # 选的凭证：凭证底稿第几行
    helper(ws, 3, 'P', '第几张')
    helper(ws, 3, 'Q', '=IF(TRIM(B3&"")="",IF(pz_nji+pz_nzh>0,1,0),IFERROR(MATCH(TRIM(B3&""),pzh_vno,0),0))', INT)
    hv = lambda k: f'IF($Q$3=0,0,INDEX(pzh_{k},$Q$3))'
    T, j, zi = hv('T'), hv('j'), hv('zi')
    helper(ws, 4, 'P', '类型')
    helper(ws, 4, 'Q', f'={T}', INT)
    helper(ws, 5, 'P', 'j')
    helper(ws, 5, 'Q', f'={j}', INT)
    helper(ws, 6, 'P', '记/转')
    helper(ws, 6, 'Q', f'={zi}', INT)
    Tc, jc, zc = '$Q$4', '$Q$5', '$Q$6'
    ws['C3'] = (f'=IF($Q$3=0,"这个月没有凭证（或者没有这个凭证号）",INDEX(pzh_vno,$Q$3)&"　日期 "&TEXT(INDEX(pzh_dt,$Q$3),"yyyy-mm-dd")'
                f'&"　附件 ___ 张")')
    ws['C3'].font = F_TOTAL
    ws.merge_cells('C3:F3')
    heads(ws, 5, 'A', ['摘要', '科目代码', '科目名称', '借方金额', '贷方金额'], height=24)
    # ---------------------------------------------------------------- 候选分录（隐藏 K 起）：每一类凭证的分录
    # 记账：资金台账 A、B；转账：来源镜像的分录位置；手工：同一张的每一行；系统：系统凭证的每一行
    c0 = 11
    cols = {k: CL(c0 + i) for i, k in enumerate(['n', 'k', 'a', 'dc', 'cc'])}
    for k, L_ in cols.items():
        head(ws, 5, L_, k, helper=True)
        ws.column_dimensions[L_].hidden = True
    for c_ in 'HIPQ':
        ws.column_dimensions[c_].hidden = True
    r0 = 6
    for n in range(1, NC + 1):
        y = r0 + n - 1
        helper(ws, y, cols['n'], n, INT)
        ks, as_ = [], []
        for p_, mk, vd, name, sl in SRC_T:
            if p_ == 'sg':
                row = f'IFERROR(MATCH(INDEX(sg_gk,MAX(1,{jc}))*100+{n},sg_lk,0),0)'
                ks.append(f'IF({row}=0,0,INDEX(sg_kA,{row}))')
                as_.append(f'IF({row}=0,0,INDEX(sg_aA,{row}))')
            elif n <= len(sl):
                X = sl[n - 1]
                ks.append(f'INDEX({p_}_k{X},MAX(1,{jc}))')
                as_.append(f'INDEX({p_}_a{X},MAX(1,{jc}))')
            else:
                ks.append('0')
                as_.append('0')
        for st in range(1, len(SYS_T) + 1):
            row = f'IFERROR(MATCH({st * 1000 + n},sys_lk,0),0)'
            ks.append(f'IF({row}=0,0,INDEX(sys_k,{row}))')
            as_.append(f'IF({row}=0,0,INDEX(sys_amt,{row}))')
        zj_k = f'INDEX(zj_k{"AB"[n - 1]},MAX(1,{jc}))' if n <= 2 else '0'
        zj_a = f'INDEX(zj_a{"AB"[n - 1]},MAX(1,{jc}))' if n <= 2 else '0'
        helper(ws, y, cols['k'], f'=IF({zc}=1,{zj_k},IF({zc}=2,CHOOSE({Tc},{",".join(ks)}),0))', '0')
        helper(ws, y, cols['a'], f'=IF(N({cols["k"]}{y})<=0,0,IF({zc}=1,{zj_a},IF({zc}=2,CHOOSE({Tc},{",".join(as_)}),0)))', MONEY)
        a = f'{cols["a"]}{y}'
        prev_d = '0' if n == 1 else f'{cols["dc"]}{y - 1}'
        prev_c = '0' if n == 1 else f'{cols["cc"]}{y - 1}'
        helper(ws, y, cols['dc'], f'={prev_d}+IF({a}>0.005,1,0)', INT)
        helper(ws, y, cols['cc'], f'={prev_c}+IF({a}<-0.005,1,0)', INT)
    rng = lambda k: f'${cols[k]}${r0}:${cols[k]}${r0 + NC - 1}'
    D = f'${cols["dc"]}${r0 + NC - 1}'
    Cn = f'${cols["cc"]}${r0 + NC - 1}'
    # ---------------------------------------------------------------- 显示：借方在前；最后一行下面是合计、制单审核
    memo = memo_f(Tc, jc, zc)
    helper(ws, 8, 'P', '摘要')
    ws['Q8'] = f'=IF($Q$3=0,"",{memo})'
    n_lines = f'({D}+{Cn})'
    for r in range(1, NC + 3):
        y = r0 + r - 1
        sl_ = f'IF({r}<={D},MATCH({r},{rng("dc")},0),IF({r}<={n_lines},MATCH({r}-{D},{rng("cc")},0),0))'
        helper(ws, y, 'G', f'=IFERROR({sl_},0)', INT)
        kk = f'INDEX({rng("k")},$G{y})'
        aa = f'INDEX({rng("a")},$G{y})'
        kind = f'IF($G{y}>0,1,IF({r}={n_lines}+1,2,IF({r}={n_lines}+2,3,0)))'
        helper(ws, y, 'H', f'={kind}', INT)
        cells = [('A', f'=CHOOSE($H{y}+1,"",$Q$8,"合　计",IF($Q$3=0,"","制单：　　　审核：　　　记账："))', GEN),
                 ('B', f'=IF($H{y}=1,{kcode(kk)},"")', GEN), ('C', f'=IF($H{y}=1,{kname(kk)},"")', GEN),
                 ('D', f'=IF($H{y}=1,IF({aa}>0,{aa},""),IF($H{y}=2,INDEX(pzh_dr,$Q$3),""))', MONEY),
                 ('E', f'=IF($H{y}=1,IF({aa}<0,-{aa},""),IF($H{y}=2,INDEX(pzh_cr,$Q$3),""))', MONEY)]
        for col_, f, fmt in cells:
            c = auto(ws, y, col_, f, fmt)
            c.fill = PatternFill(fill_type=None)
            c.border = NO_BORDER
            c.alignment = Alignment(vertical='center', wrap_text=col_ in 'AC')
    ws.column_dimensions['G'].hidden = True
    ws.conditional_formatting.add(f'A{r0}:E{r0 + NC + 1}', FormulaRule(formula=[f'$H{r0}=2'], border=BORDER, font=Font(bold=True),
                                                                       fill=fill('FFFCE4D6')))
    ws.conditional_formatting.add(f'A{r0}:E{r0 + NC + 1}', FormulaRule(formula=[f'$H{r0}=1'], border=BORDER))
    x = r0 + NC + 2
    plain(ws, 4, 'D', '=IF($Q$3=0,"",IF(ABS(INDEX(pzh_dr,$Q$3)-INDEX(pzh_cr,$Q$3))<0.005,"借贷平衡 ✓","借贷不平 ✗"))')
    ws['D4'].font = F_WARN
    # 分录比列得下的多：月底的系统凭证（确认住宿收入每个客人、渠道一行）
    nsys = f'IF(AND({zc}=2,{Tc}>{len(SRC_T)}),COUNTIFS(sys_t,{Tc}-{len(SRC_T)},sys_nz,1),0)'
    plain(ws, 4, 'A', f'=IF({nsys}>{NC},"这张凭证有 "&{nsys}&" 行分录，下面只列了前 {NC} 行（合计是全部的）","")')
    ws['A4'].font = F_WARN
    widths(ws, {'A': 34, 'B': 10, 'C': 34, 'D': 15, 'E': 15, 'F': 2})
    ROWS['pz'] = dict(r0=r0, nc=NC)
    # 打印到制单、审核那一行
    helper(ws, 7, 'P', '打印到')
    helper(ws, 7, 'Q', f'={r0}+{n_lines}+1', INT)
    PRINT[ws.title] = f"'{ws.title}'!$A$1:INDEX('{ws.title}'!$E$1:$E${x},'{ws.title}'!$Q$7)"
    page(ws, False, None, None)



# ===================================================================== 使用说明
def build_sm(ws, phys, used, demo):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, '使用说明（报表本）', 'B')
    r = 2
    if demo:
        ws.cell(r, 1, guidejd.DEMO_LINE).font = F_WARN
        r += 1
    for sec, lines in guidejd.report_guide(phys, used):
        r += 1
        section(ws, r, sec)
        r += 1
        for t in lines:
            c = ws.cell(r, 1, t)
            c.font = F_PLAIN
            c.alignment = A_TOPWRAP
            ws.merge_cells(f'A{r}:B{r}')
            ws.row_dimensions[r].height = max(18, 15 * (len(t) // 60 + 1))
            r += 1
    widths(ws, {'A': 100, 'B': 20})
    page(ws, False, None, f"'{ws.title}'!$A$1:$B${r}")
