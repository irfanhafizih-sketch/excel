"""Report book, part D: 科目余额表, 明细账（按起止日期查询）, 凭证列表（首页选的月份的全部凭证）, 记账凭证（一张一张看、打印）, 贷款明细."""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font, Alignment, Border, Side, PatternFill
from rbase96 import *
from report96 import top, lined
from ledger96c import vline, VL_KEYS, kcode, kname, N_HDR, HDR, SEQ, VT_MEMO, E5, MX_SRC, N_AUXL

N_PZL = 150 if SMALL else 1500       # 凭证列表最多列几行分录
N_PZV = 20 if SMALL else 60          # 一张记账凭证最多几行
N_MXL = 60 if SMALL else 1000        # 明细账最多列几行
_thin = Side(style='thin', color='FF808080')
_med = Side(style='medium', color='FF404040')


def _sel(ws, cell, fmt=None):
    c = ws[cell]
    c.fill = FILL_INPUT
    c.font = F_INPUT
    c.border = BORDER
    if fmt:
        c.number_format = fmt
    return c


# ===================================================================== 科目余额表
def build_kmb(ws, r):
    from ledger96b import N_KMD
    last = 'J'
    top(ws, '科目余额表', last, '首页选的月份：期初＝月初的余额，本月、本年（1 月到选的月份）的借方贷方发生额，期末＝月底的余额；余额借方为正放借方栏，'
                         '贷方放贷方栏。一级科目粗体，下面缩进的是明细科目和辅助项（资金账户、收支类别、资产类别、贷款）。损益科目每月月底自动结转本年利润，'
                         '所以月底余额是 0，发生额借方＝贷方（含结转）。合计只加一级科目，借方合计应该等于贷方合计。往来单位的余额看【往来账龄】【明细账】。',
        note_h=58)
    widths(ws, {'A': 12, 'B': 36})
    for col_ in 'CDEFGHIJ':
        ws.column_dimensions[col_].width = 15
    for col_, text in (('A', '科目代码'), ('B', '科目名称')):
        ws.merge_cells(f'{col_}4:{col_}5')
        head(ws, 4, col_, text)
    for c0, text in (('C', '期初余额（月初）'), ('E', '本月发生额'), ('G', '本年累计发生额'), ('I', '期末余额（月末）')):
        c1 = CL(CI(c0) + 1)
        ws.merge_cells(f'{c0}4:{c1}4')
        head(ws, 4, c0, text)
        head(ws, 4, c1, None)
        head(ws, 5, c0, '借方')
        head(ws, 5, c1, '贷方')
    ws.row_dimensions[4].height = 22
    ws.row_dimensions[5].height = 20
    cond = '(kmd_typ=1)*(kmd_lvl=1)*(kmd_act=1)'
    total(ws, 6, 'A', None)
    total(ws, 6, 'B', '合计（一级科目）')
    pos = lambda col: f'=SUMPRODUCT({cond}*(kmd_{col}>0)*kmd_{col})'
    neg = lambda col: f'=SUMPRODUCT({cond}*(kmd_{col}<0)*-kmd_{col})'
    for col_, f in (('C', pos('tb')), ('D', neg('tb')), ('E', f'=SUMPRODUCT({cond}*kmd_xdm)'), ('F', f'=SUMPRODUCT({cond}*kmd_xcm)'),
                    ('G', f'=SUMPRODUCT({cond}*kmd_xdy)'), ('H', f'=SUMPRODUCT({cond}*kmd_xcy)'), ('I', pos('te')), ('J', neg('te'))):
        total(ws, 6, col_, f, MONEY)
    diff = lambda a, b: f'ROUND({a}6-{b}6,2)'
    auto(ws, 3, 'A', (f'=IF(AND(ABS({diff("C", "D")})<0.005,ABS({diff("E", "F")})<0.005,ABS({diff("G", "H")})<0.005,'
                      f'ABS({diff("I", "J")})<0.005),"借贷平衡（期初、本月、本年、期末的借方合计都等于贷方合计）",'
                      f'"借贷不平：期初差 "&TEXT({diff("C", "D")},"#,##0.00")&"，本月差 "&TEXT({diff("E", "F")},"#,##0.00")&"，本年差 "&'
                      f'TEXT({diff("G", "H")},"#,##0.00")&"，期末差 "&TEXT({diff("I", "J")},"#,##0.00"))'), None)
    ws.merge_cells('A3:J3')
    cf_bad(ws, 'A3', 'LEFT($A$3,4)="借贷不平"')
    hc = 'L'
    n = N_KMD
    r0 = 7
    nm('报_科目行数', f"'{ws.title}'!$M$2")
    helper(ws, 2, 'M', '=COUNT(kmd_ks)', INT)
    for k in range(1, n + 1):
        x = r0 + k - 1
        helper(ws, x, hc, f'=IF({k}>报_科目行数,0,IFERROR(MATCH(SMALL(kmd_ks,{k}),kmd_ks,0),0))', INT)
        i = f'${hc}{x}'
        cells = {'A': f'INDEX(kmd_code,{i})&""', 'B': f'INDEX(kmd_name,{i})&""',
                 'C': f'MAX(0,INDEX(kmd_tb,{i}))', 'D': f'MAX(0,-INDEX(kmd_tb,{i}))',
                 'E': f'INDEX(kmd_xdm,{i})', 'F': f'INDEX(kmd_xcm,{i})', 'G': f'INDEX(kmd_xdy,{i})', 'H': f'INDEX(kmd_xcy,{i})',
                 'I': f'MAX(0,INDEX(kmd_te,{i}))', 'J': f'MAX(0,-INDEX(kmd_te,{i}))'}
        for col_, v in cells.items():
            auto(ws, x, col_, f'=IF({i}=0,"",{v})', None if col_ in 'AB' else MONEY)
    ws.column_dimensions[hc].hidden = True
    ws.column_dimensions['M'].hidden = True
    r1 = r0 + n - 1
    ws.conditional_formatting.add(f'A{r0}:J{r1}', FormulaRule(
        formula=[f'AND(${hc}{r0}>0,INDEX(kmd_typ,MAX(1,${hc}{r0}))=1,INDEX(kmd_lvl,MAX(1,${hc}{r0}))=1)'],
        font=Font(bold=True), border=BORDER))
    lined(ws, f'A{r0}:J{r1}', f'${hc}{r0}>0')
    ws.freeze_panes = 'C7'
    landscape(ws)
    PRINT[ws.title] = f"'{ws.title}'!$A$1:INDEX('{ws.title}'!$J$1:$J${r1},6+报_科目行数)"
    ROWS['kmb_r0'] = r0


# ===================================================================== 凭证列表
def build_pzl(ws, r):
    last = 'G'
    top(ws, '凭证列表', last, '首页选的月份的全部凭证：记账凭证（资金台帐一行一张，记-001 起）、转账凭证（售电、购电、资产入账和处置、跨月费用、手工凭证、'
                         '月底的计提折旧摊销、计提利息、结转损益，12 月再加年末结转，转-001 起）。每张凭证借方在前。要一张一张看或打印，到【记账凭证】选凭证号。',
        note_h=44)
    widths(ws, {'A': 10, 'B': 12, 'C': 34, 'D': 10, 'E': 40, 'F': 15, 'G': 15})
    heads(ws, 4, 'A', ['凭证号', '日期', '摘要', '科目代码', '科目名称', '借方', '贷方'], height=24)
    hk = ['i', 's', 'l'] + VL_KEYS
    HCs = {k: CL(9 + n_) for n_, k in enumerate(hk)}
    caps = '&'.join(f'IF(vc_{s_}>{n},"；{nm_}超过 {n} 张，只列前 {n} 张","")' for t, s_, n in HDR if t <= 7
                    for nm_ in [{1: '记账凭证', 2: '售电', 3: '购电', 4: '资产入账', 5: '资产处置', 6: '跨月费用', 7: '手工凭证'}[t]])
    hidden_names(ws, [('凭行数', f'=INDEX(pzh_L0,{N_HDR})+INDEX(pzh_nl,{N_HDR})', INT),
                      ('凭转张数', '=IF(凭月=0,0,INDEX(pzm_nzh,凭月))', INT)], 'X', 'Y')
    auto(ws, 3, 'A', (f'=IF(凭月=0,"首页选的月份不在这套账的期间里",期间&"：记账凭证 "&vc_zj&" 张，转账凭证 "&凭转张数&" 张，分录 "&凭行数&" 行"'
                      f'&IF(凭行数>{N_PZL},"（只列前 {N_PZL} 行）","")&{caps})'), None)
    ws.merge_cells('A3:E3')
    r0 = 5
    r1 = r0 + N_PZL - 1
    total(ws, 3, 'F', f'=SUM(F{r0}:F{r1})', MONEY)
    total(ws, 3, 'G', f'=SUM(G{r0}:G{r1})', MONEY)
    for i in range(1, N_PZL + 1):
        x = r0 + i - 1
        c = lambda k: f'{HCs[k]}{x}'
        helper(ws, x, HCs['i'], i, INT)
        helper(ws, x, HCs['s'], f'=IF({i}>凭行数,0,MATCH({i}-0.5,pzh_L0,1))', INT)
        helper(ws, x, HCs['l'], f'=IF({c("s")}=0,0,{i}-INDEX(pzh_L0,{c("s")}))', INT)
        for k, f in vline(c, c('s'), c('l')).items():
            helper(ws, x, HCs[k], f, None if k == 'memo' else MONEY if k == 'vv' else '0')
        s_, l_, kk, vv = c('s'), c('l'), c('kk'), c('vv')
        auto(ws, x, 'A', f'=IF(AND({s_}>0,{l_}=1),INDEX(pzh_vno,{s_}),"")', None)
        auto(ws, x, 'B', f'=IF(AND({s_}>0,{l_}=1),INDEX(pzh_dt,{s_}),"")', DATE)
        auto(ws, x, 'C', f'=IF({s_}=0,"",{c("memo")})', None)
        auto(ws, x, 'D', f'=IF({s_}=0,"",{kcode(kk)})', None)
        auto(ws, x, 'E', f'=IF({s_}=0,"",{kname(kk)})', None)
        auto(ws, x, 'F', f'=IF(AND({s_}>0,{vv}>0),{vv},"")', MONEY)
        auto(ws, x, 'G', f'=IF(AND({s_}>0,{vv}<0),-{vv},"")', MONEY)
    for k in hk:
        ws.column_dimensions[HCs[k]].hidden = True
    sc, lc = HCs['s'], HCs['l']
    ws.conditional_formatting.add(f'A{r0}:G{r1}', FormulaRule(
        formula=[f'AND(${sc}{r0}>0,${lc}{r0}=1)'], border=Border(left=_thin, right=_thin, top=_med, bottom=_thin)))
    lined(ws, f'A{r0}:G{r1}', f'${sc}{r0}>0')
    ws.freeze_panes = 'A5'
    landscape(ws)
    PRINT[ws.title] = f"'{ws.title}'!$A$1:INDEX('{ws.title}'!$G$1:$G${r1},4+MIN({N_PZL},凭行数))"
    ROWS['pzl_r0'] = r0


# ===================================================================== 记账凭证
def build_pz(ws, r):
    last = 'E'
    widths(ws, {'A': 40, 'B': 11, 'C': 36, 'D': 16, 'E': 16, 'F': 3, 'G': 32, 'H': 14})
    ws.merge_cells('A1:E1')
    c = ws['A1']
    c.value = '=IF(凭选=0,"记 账 凭 证",IF(INDEX(pzh_zi,凭选)=1,"记 账 凭 证","转 账 凭 证"))'
    c.font = Font(name=FONT, size=18, bold=True)
    c.alignment = Alignment(horizontal='center', vertical='center')
    ws.row_dimensions[1].height = 34
    # 选凭证号（右边，不印）
    plain(ws, 2, 'G', '选凭证号（空着＝本月第一张）：')
    _sel(ws, 'H2')
    ws['H2'].number_format = '@'
    dv_list(ws, f"='{PZD}'!$" + _lst_col() + f"${D0}:$" + _lst_col() + f"${D0 + N_HDR - 1}", 'H2')
    t = 'TRIM($H$2&"")'
    num = f'IFERROR(--SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({t},"记",""),"转",""),"-",""),"－","")," ",""),0)'
    zi = f'IF(LEFT({t},1)="转",2,1)'
    hidden_names(ws, [('凭选', f'=IF({t}="",IFERROR(MATCH(1,pzh_cum,0),0),IFERROR(MATCH({zi}*10000+{num},pzh_zk,0),0))', INT),
                      ('凭选行', '=IF(凭选=0,0,INDEX(pzh_nl,凭选))', INT)], 'J', 'K')
    auto(ws, 3, 'G', (f'=IF(凭月=0,"首页选的月份不在这套账的期间里",IF(凭选=0,IF({t}="","这个月没有凭证","这个月没有这个凭证号："&{t}),'
                      f'期间&"共 "&(vc_zj+凭转张数)&" 张凭证（记 "&vc_zj&" 张、转 "&凭转张数&" 张），这是第 "&INDEX(pzh_cum,凭选)&" 张"))'), None)
    ws['G3'].alignment = A_WRAP
    plain(ws, 4, 'G', '换别的月份：首页 B4、D4。整个月的凭证看【凭证列表】。')
    ws['G4'].alignment = A_WRAP
    ws.row_dimensions[3].height = 44
    ws.row_dimensions[4].height = 30
    # 抬头
    auto(ws, 2, 'A', '="单位："&公司名', None)
    auto(ws, 2, 'C', '=IF(凭选=0,"","日期："&TEXT(INDEX(pzh_dt,凭选),"yyyy年m月d日"))', None)
    ws['C2'].alignment = Alignment(horizontal='center', vertical='center')
    auto(ws, 2, 'E', '=IF(凭选=0,"","凭证号："&INDEX(pzh_vno,凭选))', None)
    ws['E2'].alignment = Alignment(horizontal='right', vertical='center')
    heads(ws, 3, 'A', ['摘要', '科目代码', '科目名称', '借方金额', '贷方金额'], height=24)
    hk = ['l', 'seg'] + VL_KEYS
    HCs = {k: CL(12 + n_) for n_, k in enumerate(hk)}
    r0 = 4
    nrow = N_PZV + 2
    r1 = r0 + nrow - 1
    for l in range(1, nrow + 1):
        x = r0 + l - 1
        cc = lambda k: f'{HCs[k]}{x}'
        helper(ws, x, HCs['l'], l, INT)
        helper(ws, x, HCs['seg'], f'=IF(凭选=0,0,IF({l}<=MIN(凭选行,{N_PZV}),1,IF({l}=MIN(凭选行,{N_PZV})+1,2,IF({l}=MIN(凭选行,{N_PZV})+2,3,0))))', INT)
        for k, f in vline(cc, '凭选', cc('l')).items():
            helper(ws, x, HCs[k], f, None if k == 'memo' else MONEY if k == 'vv' else '0')
        seg, kk, vv = cc('seg'), cc('kk'), cc('vv')
        dsum = f'SUMIFS(${HCs["vv"]}${r0}:${HCs["vv"]}${r1},${HCs["seg"]}${r0}:${HCs["seg"]}${r1},1,${HCs["vv"]}${r0}:${HCs["vv"]}${r1},">0")'
        csum = f'-SUMIFS(${HCs["vv"]}${r0}:${HCs["vv"]}${r1},${HCs["seg"]}${r0}:${HCs["seg"]}${r1},1,${HCs["vv"]}${r0}:${HCs["vv"]}${r1},"<0")'
        cells = {
            'A': f'=CHOOSE({seg}+1,"",{cc("memo")},"合　计","会计主管：")',
            'B': f'=CHOOSE({seg}+1,"",{kcode(kk)},"","记账：")',
            'C': f'=CHOOSE({seg}+1,"",{kname(kk)},"人民币（大写）："&{cn_upper(dsum)},"审核：　　　　　　出纳：")',
            'D': f'=CHOOSE({seg}+1,"",IF({vv}>0,{vv},""),{dsum},"制单：")',
            'E': f'=CHOOSE({seg}+1,"",IF({vv}<0,-{vv},""),{csum},"")',
        }
        for col_, f in cells.items():
            c_ = auto(ws, x, col_, f, MONEY if col_ in 'DE' else None)
            c_.alignment = A_WRAP
            c_.fill, c_.border = PatternFill(fill_type=None), Border()     # 框线、底色只画用到的行（下面的条件格式）
        ws.row_dimensions[x].height = 26
    for k in hk:
        ws.column_dimensions[HCs[k]].hidden = True
    for k in ('J', 'K'):
        ws.column_dimensions[k].hidden = True
    sg = HCs['seg']
    ws.conditional_formatting.add(f'A{r0}:E{r1}', FormulaRule(formula=[f'${sg}{r0}=2'], font=Font(bold=True), border=BORDER, fill=FILL_AUTO))
    ws.conditional_formatting.add(f'A{r0}:E{r1}', FormulaRule(formula=[f'${sg}{r0}=1'], border=BORDER, fill=FILL_AUTO))
    landscape(ws)
    PRINT[ws.title] = f"'{ws.title}'!$A$1:INDEX('{ws.title}'!$E$1:$E${r1},3+MIN(凭选行,{N_PZV})+2)"
    ROWS['pz_r0'] = r0


def _lst_col():
    from ledger96c import HC_
    return HC_['lst']


# ===================================================================== 明细账
def build_mxz(ws, r):
    last = 'H'
    top(ws, '明细账', last, 'B3 选科目（从下拉选，或填代码，例如 1002、2203、5602；一级科目含下面的明细科目），D3 选辅助项（往来单位、资金账户、收支类别、'
                       '资产类别、贷款，空着＝全部），F3、H3 填起止日期（空着＝首页选的年份 1 月 1 日到选的月底）。期初余额＝起始日期以前的余额；'
                       '月底的计提折旧摊销、计提利息、结转损益是系统自动的分录。余额借方为正：方向「借」「贷」。', note_h=58)
    widths(ws, {'A': 12, 'B': 10, 'C': 36, 'D': 40, 'E': 15, 'F': 15, 'G': 6, 'H': 16})
    for col_, text in (('A', '科目'), ('C', '辅助项'), ('E', '起始日期'), ('G', '截止')):
        plain(ws, 3, col_, text)
        ws[f'{col_}3'].alignment = Alignment(horizontal='right', vertical='center')
    _sel(ws, 'B3')
    _sel(ws, 'D3')
    _sel(ws, 'F3', DATE)
    _sel(ws, 'H3', DATE)
    ws['B3'].number_format = '@'
    ws['D3'].number_format = '@'
    dv_list(ws, '=mx_kmlist', 'B3')
    dv_list(ws, '=mx_auxlist', 'D3')
    hk = ['t', 'key', 'dt', 'seq', 'src', 'row', 'q', 'm', 'kk', 'amt', 'vno', 'memo', 'bal', 'seg']
    HCs = {k: CL(10 + n_) for n_, k in enumerate(hk)}
    blk = lambda s_: (f'vz_{s_}', f'mxd_{s_}')
    s1 = 'mx_s*100000'
    e1 = '(mx_e+1)*100000'
    srcs = [s_ for s_, *_x in MX_SRC]
    # 期初、本期合计
    opening_pl = '+'.join(f'SUMIFS(vz_{s_},mxd_{s_},">="&mx_mst*100000,mxd_{s_},"<"&{s1})' for s_ in srcs)
    opening_bs = ('SUM(mxq_v)+' + '+'.join(f'SUMIFS(vz_{s_},mxd_{s_},">0",mxd_{s_},"<"&{s1})' for s_ in srcs)
                  + f'+SUMIFS(mxv_amt,mxv_key,">0",mxv_key,"<"&{s1})')
    per = lambda sign: ('+'.join(f'SUMIFS(vz_{s_},mxd_{s_},">="&{s1},mxd_{s_},"<"&{e1},vz_{s_},"{sign}0")' for s_ in srcs)
                        + f'+SUMIFS(mxv_amt,mxv_key,">="&{s1},mxv_key,"<"&{e1},mxv_amt,"{sign}0")')
    items = [('明细期初', f'=IF(mx_ok=0,0,ROUND(IF(mx_pl=1,{opening_pl},{opening_bs}),2))', MONEY),
             ('明细借方', f'=IF(mx_ok=0,0,ROUND({per(">")},2))', MONEY),
             ('明细贷方', f'=IF(mx_ok=0,0,ROUND(-({per("<")}),2))', MONEY),
             ('明细行数', f'=IF(mx_ok=0,0,COUNTIFS(mxd_all,">="&{s1},mxd_all,"<"&{e1}))', INT),
             ('明细列数', f'=MIN({N_MXL},明细行数)', INT),
             ('明细前', f'=IF(mx_ok=0,0,COUNTIF(mxd_all,"<"&{s1}))', INT)]
    hidden_names(ws, items, 'X', 'Y')
    msg = ('=IF(TRIM($B$3&"")="","先在 B3 选科目",IF(mx_km<0,"B3 的科目不在【会计科目】表",IF(mx_aux<0,IF(mx_ax=0,"这个科目没有辅助核算，D3 要空着",'
           '"D3 的辅助项对不上（从下拉选）"),IF(mx_s>mx_e,"起始日期晚于截止日期",'
           'INDEX(kmc_code,mx_km)&" "&INDEX(kmc_name,mx_km)&IF(TRIM($D$3&"")="","","—"&TRIM($D$3&""))&"　"&TEXT(mx_s,"yyyy-mm-dd")&" 至 "&'
           f'TEXT(mx_e,"yyyy-mm-dd")&"　共 "&明细行数&" 行"&IF(明细行数>{N_MXL},"（只列前 {N_MXL} 行，缩短日期范围看后面的）","")))))')
    auto(ws, 4, 'A', msg, None)
    ws.merge_cells('A4:H4')
    cf_bad(ws, 'A4', 'OR(mx_km<0,mx_aux<0,mx_s>mx_e)')
    heads(ws, 5, 'A', ['日期', '凭证号', '摘要', '科目（明细）', '借方', '贷方', '方向', '余额'], height=24)
    # 第 6 行：期初余额
    dirn = lambda b: f'IF(ABS({b})<0.005,"平",IF({b}>0,"借","贷"))'
    total(ws, 6, 'A', '=IF(mx_ok=0,"",mx_s)', DATE)
    total(ws, 6, 'C', '=IF(mx_ok=0,"",IF(AND(MONTH(mx_s)=1,DAY(mx_s)=1),"上年结转","期初余额"))')
    for col_ in ('B', 'D', 'E', 'F'):
        total(ws, 6, col_, None)
    total(ws, 6, 'G', f'=IF(mx_ok=0,"",{dirn("明细期初")})')
    total(ws, 6, 'H', '=IF(mx_ok=0,"",ABS(明细期初))', MONEY)
    r0 = 7
    nrow = N_MXL + 2
    r1 = r0 + nrow - 1
    pz = lambda k, m_: f'INDEX(pzm_{k},{m_})'
    for t in range(1, nrow + 1):
        x = r0 + t - 1
        c = lambda k: f'{HCs[k]}{x}'
        key, dt, seq, src, row, q, m = (c(k) for k in ('key', 'dt', 'seq', 'src', 'row', 'q', 'm'))
        helper(ws, x, HCs['t'], t, INT)
        helper(ws, x, HCs['key'], f'=IF({t}>明细列数,0,SMALL(mxd_all,明细前+{t}))', '0')
        helper(ws, x, HCs['dt'], f'=IF({key}=0,0,INT({key}/100000))', DATE)
        helper(ws, x, HCs['seq'], f'=IF({key}=0,0,{key}-{dt}*100000)', INT)
        th = lambda k: SEQ[k][0]
        helper(ws, x, HCs['src'], (f'=IF({key}=0,0,IF({seq}>=90000,6,IF({seq}<{th("gj")},1,IF({seq}<{th("zc")},2,'
                                   f'IF({seq}<{th("zj")},3,IF({seq}<{th("sg")},4,5))))))'), INT)
        offs = [SEQ[k] for k in ('sd', 'gj', 'zc', 'zj', 'sg')]
        off_ch = 'CHOOSE(' + src + ',' + ','.join(str(o) for o, _n in offs) + ',0)'
        n_ch = 'CHOOSE(' + src + ',' + ','.join(str(n_) for _o, n_ in offs) + ',1)'
        helper(ws, x, HCs['row'], f'=IF(OR({src}=0,{src}=6),0,INT(({seq}-{off_ch})/{n_ch})+1)', INT)
        helper(ws, x, HCs['q'], f'=IF({src}=0,0,IF({src}=6,{seq}-90000,{seq}-{off_ch}-({row}-1)*{n_ch}+1))', INT)
        helper(ws, x, HCs['m'], f'=IF({key}=0,0,(YEAR({dt})-YEAR(开账日期))*12+MONTH({dt})-MONTH(开账日期)+1)', INT)
        helper(ws, x, HCs['kk'], (f'=IF({src}=0,0,CHOOSE({src},INDEX(kz_sd,{row},{q}),INDEX(kz_gj,{row},{q}),INDEX(kz_zc,{row},{q}),'
                                  f'INDEX(kz_zj,{row},{q}),INDEX(kz_sg,{row}),mx_km*1000+MAX(0,mx_aux)))'), '0')
        helper(ws, x, HCs['amt'], (f'=IF({src}=0,0,CHOOSE({src},INDEX(vz_sd,{row},{q}),INDEX(vz_gj,{row},{q}),INDEX(vz_zc,{row},{q}),'
                                   f'INDEX(vz_zj,{row},{q}),INDEX(vz_sg,{row}),INDEX(mxv_amt,{m},{q})))'), MONEY)
        cnt = lambda rng_, mm, rw: f'COUNTIFS({rng_},">"&{mm}*100000,{rng_},"<="&{mm}*100000+{rw})'
        sdm, gjm = f'INDEX({r.sd("mi")},{row})', f'INDEX({r.gj("mi")},{row})'
        zam, zdm = f'INDEX({r.zc("bi")},{row})', f'INDEX({r.zc("di")},{row})'
        zxm, sgm = f'INDEX({r.zj("gi")},{row})', f'INDEX({r.sg("mi")},{row})'
        sgn = f'INDEX({r.sg("nn")},{row})'
        vt_no = (f'{pz("bsys", m)}+CHOOSE({q},1,{pz("fdep", m)}+1,{pz("fdep", m)}+{pz("fint", m)}+1,'
                 f'{pz("fdep", m)}+{pz("fint", m)}+{pz("fcl", m)}+1,{pz("fdep", m)}+{pz("fint", m)}+{pz("fcl", m)}+1)')
        zhuan = lambda no: f'"转-"&TEXT({no},"000")'
        vno = (f'=IF({src}=0,"",CHOOSE({src},{zhuan(cnt("sd_vk", sdm, row))},{zhuan(f"{pz("bgj", gjm)}+{cnt("gj_vk", gjm, row)}")},'
               f'IF({q}<=2,{zhuan(f"{pz("bza", zam)}+{cnt("zc_vkA", zam, row)}")},{zhuan(f"{pz("bzd", zdm)}+{cnt("zc_vkC", zdm, row)}")}),'
               f'IF({q}<=2,INDEX({r.zj("vno")},{row})&"",{zhuan(f"{pz("bzx", zxm)}+{cnt("zj_vkC", zxm, row)}")}),'
               f'{zhuan(f"{pz("bsg", sgm)}+{cnt("sg_vk", sgm, sgn)}")},{zhuan(vt_no)}))')
        helper(ws, x, HCs['vno'], vno, None)
        zjmemo = f'TRIM(INDEX({r.zj("memo")},{row})&"")'
        memo = (f'=IF({src}=0,"",CHOOSE({src},"售电 "&TRIM(INDEX({r.sd("party")},{row})&"")&" "&TRIM(INDEX({r.sd("period")},{row})&""),'
                f'"购电 "&TEXT(INDEX({r.gj("mu")},{row}),"yyyy年m月")&"电费",'
                f'IF({q}<=2,"资产入账 ","资产处置 ")&TRIM(INDEX({r.zc("no")},{row})&"")&" "&TRIM(INDEX({r.zc("name")},{row})&""),'
                f'IF({q}<=2,IF({zjmemo}="",TRIM(INDEX({r.zj("cat")},{row})&""),{zjmemo}),"跨月费用转入："&{zjmemo}),'
                f'TRIM(INDEX({r.sg("memo")},{row})&""),{chooser(VT_MEMO, q)}))')
        helper(ws, x, HCs['memo'], memo, None)
        prevbal = '明细期初' if t == 1 else f'{HCs["bal"]}{x - 1}'
        helper(ws, x, HCs['bal'], f'=IF({key}=0,{prevbal},ROUND({prevbal}+{c("amt")},2))', MONEY)
        helper(ws, x, HCs['seg'], f'=IF(mx_ok=0,0,IF({t}<=明细列数,1,IF({t}=明细列数+1,2,IF({t}=明细列数+2,3,0))))', INT)
        seg, amt, bal = c('seg'), c('amt'), c('bal')
        cells = {
            'A': (f'=CHOOSE({seg}+1,"",{dt},"","")', DATE),
            'B': (f'=CHOOSE({seg}+1,"",{c("vno")},"","")', None),
            'C': (f'=CHOOSE({seg}+1,"",{c("memo")},"本期合计","期末余额")', None),
            'D': (f'=CHOOSE({seg}+1,"",{kname(c("kk"))},"","")', None),
            'E': (f'=CHOOSE({seg}+1,"",IF({amt}>0,{amt},""),明细借方,"")', MONEY),
            'F': (f'=CHOOSE({seg}+1,"",IF({amt}<0,-{amt},""),明细贷方,"")', MONEY),
            'G': (f'=CHOOSE({seg}+1,"",{dirn(bal)},"",{dirn("明细期初+明细借方-明细贷方")})', None),
            'H': (f'=CHOOSE({seg}+1,"",ABS({bal}),"",ABS(明细期初+明细借方-明细贷方))', MONEY),
        }
        for col_, (f, fmt) in cells.items():
            auto(ws, x, col_, f, fmt)
    for k in hk:
        ws.column_dimensions[HCs[k]].hidden = True
    sg = HCs['seg']
    ws.conditional_formatting.add(f'A{r0}:H{r1}', FormulaRule(formula=[f'${sg}{r0}>=2'], font=Font(bold=True), border=BORDER))
    lined(ws, f'A{r0}:H{r1}', f'${sg}{r0}=1')
    ws.freeze_panes = 'A7'
    landscape(ws)
    PRINT[ws.title] = f"'{ws.title}'!$A$1:INDEX('{ws.title}'!$H$1:$H${r1},6+明细列数+2)"
    ROWS['mxz_r0'] = r0


# ===================================================================== 贷款明细
def build_dkm(ws, r):
    last = 'O'
    top(ws, '贷款明细', last, '① 每一笔贷款（贷款登记）：年初本金、本年借入、本年还本、月末本金、本年计提的利息、本年付的利息、月末应付利息（按月计提的才有）。'
                       '借钱、还本金在资金台帐记「借款」类别，付利息记「借款利息」类别，都要填贷款编号。② 选一笔贷款（B3），看选的年份每个月。', note_h=44)
    widths(ws, {'A': 12, 'B': 24, 'C': 10, 'D': 18, 'E': 9, 'F': 12, 'G': 15, 'H': 15, 'I': 15, 'J': 15, 'K': 15, 'L': 15, 'M': 15, 'N': 12,
                'O': 10})
    D = lambda k: lambda i: f'INDEX(dkd_{k},{i})'
    pname = lambda i: f'IF(INDEX(dkd_p,{i})>0,INDEX(wlg_name,INDEX(dkd_p,{i}))&"","")'
    cols = [('A', '贷款编号', D('no'), None, False), ('B', '贷款单位', pname, None, False),
            ('C', '类型', lambda i: f'INDEX({r.ln("type")},{i})&""', None, False),
            ('D', '借款科目', lambda i: f'IF(INDEX(dkd_km,{i})>0,INDEX(kmc_code,INDEX(dkd_km,{i}))&" "&INDEX(kmc_name,INDEX(dkd_km,{i})),"")', None, False),
            ('E', '年利率', D('rate'), RATE, False),
            ('F', '利息怎么记', lambda i: f'IF(INDEX(dkd_how,{i})=1,"按月计提","付息时记费用")', None, False),
            ('G', '年初本金', D('bs'), MONEY, True), ('H', '本年借入', D('gy'), MONEY, True), ('I', '本年还本', D('ry'), MONEY, True),
            ('J', '月末本金', D('be'), MONEY, True), ('K', '本年计提利息', D('ay'), MONEY, True), ('L', '本年已付利息', D('py'), MONEY, True),
            ('M', '月末应付利息', D('ie'), MONEY, True),
            ('N', '到期日期', lambda i: f'IF(N(INDEX({r.ln("d2u")},{i}))=0,"",INDEX({r.ln("d2u")},{i}))', DATE, False),
            ('O', '状态', lambda i: f'INDEX({r.ln("state")},{i})&""', None, False)]
    from report96 import table
    section(ws, 3, '① 每一笔贷款', 'D')
    first, end = table(ws, 5, cols, N_LN, 'dkd_kk', 'Q')
    ws.row_dimensions[5].height = 36
    plain(ws, 3, 'A', '选贷款编号：')
    _sel(ws, 'B3')
    ws['B3'].number_format = '@'
    dv_list(ws, f'=dkd_no', 'B3')
    hidden_names(ws, [('贷选', f'=IF(TRIM($B$3&"")="",IFERROR(MATCH(1,dkd_kk,0),0),IFERROR(MATCH(TRIM($B$3&""),dkd_no,0),0))', INT)],
                 'S', 'T')
    x = end + 2
    section(ws, x, '② 选的贷款每个月（选的年份）', 'A')
    auto(ws, x + 1, 'A', ('=IF(贷选=0,"没有这个贷款编号（B3 从下拉选）",INDEX(dkd_no,贷选)&"　"&IF(INDEX(dkd_p,贷选)>0,INDEX(wlg_name,'
                          'INDEX(dkd_p,贷选)),"")&"　"&IF(N(INDEX(dkd_rate,贷选))=0,"不计息","年利率 "&TEXT(INDEX(dkd_rate,贷选),"0.00%"))&"　"&IF(INDEX(dkd_how,贷选)=1,"按月计提利息",'
                          '"付息时记费用"))'), None)
    ws.merge_cells(f'A{x + 1}:J{x + 1}')
    heads(ws, x + 2, 'A', ['月份', '借入', '还本金', '月末本金', '计提的利息', '付的利息', '月末应付利息'], height=24)
    r0 = x + 3
    for i in range(1, 13):
        rr = r0 + i - 1
        m = ym(i)
        ok = f'AND(贷选>0,{m}>=1,{m}<={N_MON})'
        plain(ws, rr, 'A', f'{i}月')
        auto(ws, rr, 'B', f'=IF({ok},SUMIFS({r.zj("net")},{r.zj("lk2")},贷选*1000+{m},{r.zj("net")},">0"),"")', MONEY)
        auto(ws, rr, 'C', f'=IF({ok},-SUMIFS({r.zj("net")},{r.zj("lk2")},贷选*1000+{m},{r.zj("net")},"<0"),"")', MONEY)
        auto(ws, rr, 'D', f'=IF({ok},INDEX(dkd_bblk,贷选,{m}),"")', MONEY)
        auto(ws, rr, 'E', f'=IF({ok},INDEX(dkd_ablk,贷选,{m}),"")', MONEY)
        auto(ws, rr, 'F', f'=IF({ok},-SUMIFS({r.zj("net")},{r.zj("lk3")},贷选*1000+{m}),"")', MONEY)
        auto(ws, rr, 'G', (f'=IF({ok},ROUND(INDEX(dkd_is_,贷选)+SUM(E${r0}:E{rr})-IF(INDEX(dkd_how,贷选)=1,SUM(F${r0}:F{rr}),0),2),"")'),
             MONEY)
    rr = r0 + 12
    total(ws, rr, 'A', '全年')
    for col_ in 'BCEF':
        total(ws, rr, col_, f'=SUM({col_}{r0}:{col_}{rr - 1})', MONEY)
    total(ws, rr, 'D', None)
    total(ws, rr, 'G', None)
    ROWS.update(dkm_first=first, dkm_msg=x + 1, dkm_m0=r0)
    ws.freeze_panes = 'C6'
    landscape(ws)
    ws.print_area = f'A1:{last}{rr}'
