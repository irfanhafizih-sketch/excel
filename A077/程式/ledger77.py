"""A077 report book — the books: 月结 (monthly figures), 转账分录 (automatic vouchers), 科目余额表, 资产负债表,
现金流量表, 记账凭证. Every 资金台帐 row is one voucher (记-xxx); 转-01…转-09 are generated each month."""
from rbase77 import *

ROWS = {}

# ===================================================================================== 月结 (hidden)
YJ0 = 5                       # row of month t=0
YJ_COLS = {}                  # key -> column letter


def _yj(ws, r):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, '月结（每个月自动凭证用的数，隐藏）', 'L')
    zj, xs, cg, cb, gz, gd, jk = r.zj, r.xs, r.cg, r.cb, r.gz, r.gd, r.jk
    plain(ws, 2, 'A', '期初存货')
    auto(ws, 2, 'B', f'=SUMIFS({r.qc("dr")},{r.qc("gl")},"{WIP}")-SUMIFS({r.qc("cr")},{r.qc("gl")},"{WIP}")', MONEY)
    nm('期初存货', f"'{YJ}'!$B$2")
    cols = []

    def add(key, label, f, fmt=MONEY, param=None):
        cols.append((key, label, f, fmt, param))

    add('idx', '月序', lambda R: f'=开账序+ROW()-{YJ0}', INT)
    add('ym', '年月', lambda R: f'=INT({R("idx")}/12)*100+MOD({R("idx")},12)+1', INT)
    add('s_no', '销售不开票', lambda R: f'=SUMIFS({xs("amt")},{xs("ym")},{R("ym")},{xs("inv")},"否")')
    add('s_inv', '销售开票', lambda R: f'=SUMIFS({xs("amt")},{xs("ym")},{R("ym")},{xs("inv")},"是")')
    add('s_tax', '应收税点', lambda R: f'=SUMIFS({xs("taxpt")},{xs("ym")},{R("ym")})')
    add('s_ar', '应收合计', lambda R: f'={R("s_no")}+{R("s_inv")}+{R("s_tax")}')
    for k in range(1, N_MAP + 1):
        add(f'p{k}', f'采购{k}', lambda R, k=k: f'=SUMIFS({cg("amt")},{cg("ym")},{R("ym")},{cg("map")},{k})')
    add('p_tot', '采购合计', lambda R: '=' + '+'.join(R(f'p{k}') for k in range(1, N_MAP + 1)))
    add('p_wip', '采购进生产成本', lambda R: f'=SUMIFS({cg("amt")},{cg("ym")},{R("ym")},{cg("mgl")},"{WIP}")')
    add('z_wip', '现金付生产成本', lambda R: f'=SUMIFS({zj("out")},{zj("peer_gl")},"{WIP}",{zj("ym")},{R("ym")})'
                                         f'-SUMIFS({zj("inc")},{zj("peer_gl")},"{WIP}",{zj("ym")},{R("ym")})')
    add('has_cb', '成本明细行数', lambda R: f'=COUNTIFS({cb("ym")},{R("ym")})', INT)
    cat = lambda j: f'IFERROR(INDEX({r.sub("costlist")},{j})&"","")'
    for j in range(1, N_COSTCAT + 1):
        add(f'cb{j}', f'成本明细{j}', lambda R, j=j: f'=IF({R(f"cb{j}", 4)}="",0,SUMIFS({cb("amt")},{cb("ym")},{R("ym")},{cb("cat")},{R(f"cb{j}", 4)}))',
            param=f'={cat(j)}')
    for j in range(1, N_COSTCAT + 1):
        add(f'inc{j}', f'本月发生{j}',
            lambda R, j=j: (f'=IF({R(f"inc{j}", 4)}="",0,SUMIFS({zj("out")},{zj("peer_key")},"{WIP}|"&{R(f"inc{j}", 4)},{zj("ym")},{R("ym")})'
                            f'-SUMIFS({zj("inc")},{zj("peer_key")},"{WIP}|"&{R(f"inc{j}", 4)},{zj("ym")},{R("ym")})'
                            f'+SUMIFS({cg("amt")},{cg("ym")},{R("ym")},{cg("mkey")},"{WIP}|"&{R(f"inc{j}", 4)}))'),
            param=f'={cat(j)}')
    for j in range(1, N_COSTCAT + 1):
        add(f'cost{j}', f'结转成本{j}', lambda R, j=j: f'=IF({R(f"cost{j}", 4)}="",0,IF({R("has_cb")}>0,{R(f"cb{j}")},{R(f"inc{j}")}))',
            param=f'={cat(j)}')
    add('cost_tot', '结转成本合计', lambda R: '=' + '+'.join(R(f'cost{j}') for j in range(1, N_COSTCAT + 1)))
    add('inv_flow', '存货变动（盘点前）', lambda R: f'={R("z_wip")}+{R("p_wip")}-{R("cost_tot")}')
    yr, mo = lambda R: f'INT({R("ym")}/100)', lambda R: f'MOD({R("ym")},100)'
    add('counted', '盘点库存', lambda R: f'=IF(COUNTIFS({r.inv("A")},{yr(R)},{r.inv("B")},{mo(R)})>0,SUMIFS({r.inv("C")},{r.inv("A")},{yr(R)},{r.inv("B")},{mo(R)}),"")')
    add('book', '账面库存（盘点前）', lambda R: f'=期初存货+SUM({R("inv_flow", YJ0)}:{R("inv_flow")})+SUM({R("adj", YJ0 - 1)}:{R("adj", -1)})')
    add('adj', '盘点差异', lambda R: f'=IF({R("counted")}="",0,ROUND({R("counted")}-{R("book")},2))')
    add('w_mfg', '工资-制造', lambda R: f'=SUMIFS({gz("net")},{gz("ym")},{R("ym")},{gz("grp")},"制造")')
    add('w_adm', '工资-管理', lambda R: f'=SUMIFS({gz("net")},{gz("ym")},{R("ym")},{gz("grp")},"管理")')
    add('w_tot', '工资合计', lambda R: f'={R("w_mfg")}+{R("w_adm")}')

    def dep(R, flt):
        i = R('idx')
        return (f'SUMPRODUCT({flt}*({gd("s0")}<={i})*({gd("end")}>={i})*{gd("mdep")})'
                f'+SUMPRODUCT({flt}*({gd("last")}={i})*({gd("end")}>={i})*{gd("last_adj")})')
    add('d_fa', '折旧-固定资产', lambda R: '=' + dep(R, f'({gd("cat")}="固定资产")'))
    add('d_ia', '摊销-无形资产', lambda R: '=' + dep(R, f'({gd("cat")}="无形资产")'))
    add('d_lt', '摊销-长期待摊', lambda R: '=' + dep(R, f'({gd("cat")}="长期待摊费用")'))
    add('d_adm', '折旧摊销-管理', lambda R: '=' + dep(R, f'({gd("grp")}="管理")'))
    add('d_mfg', '折旧摊销-制造', lambda R: f'={R("d_fa")}+{R("d_ia")}+{R("d_lt")}-{R("d_adm")}')
    for key, lab, c in (('a_fa', '增加-固定资产', '固定资产'), ('a_ia', '增加-无形资产', '无形资产'), ('a_lt', '增加-长期待摊', '长期待摊费用')):
        add(key, lab, lambda R, c=c: f'=SUMIFS({gd("cost")},{gd("acq")},{R("idx")},{gd("cat")},"{c}")')
    add('a_tot', '增加合计', lambda R: f'={R("a_fa")}+{R("a_ia")}+{R("a_lt")}')
    for key, lab, c, fld in (('x_fa_c', '处置原值-固定', '固定资产', 'cost'), ('x_fa_d', '处置累计折旧', '固定资产', 'cum_disp'),
                             ('x_ia_c', '处置原值-无形', '无形资产', 'cost'), ('x_ia_d', '处置累计摊销', '无形资产', 'cum_disp'),
                             ('x_lt_c', '处置原值-长摊', '长期待摊费用', 'cost'), ('x_lt_d', '处置已摊-长摊', '长期待摊费用', 'cum_disp')):
        add(key, lab, lambda R, c=c, fld=fld: f'=SUMIFS({gd(fld)},{gd("disp")},{R("idx")},{gd("cat")},"{c}")')
    add('x_loss', '处置损失', lambda R: f'={R("x_fa_c")}-{R("x_fa_d")}+{R("x_ia_c")}-{R("x_ia_d")}+{R("x_lt_c")}-{R("x_lt_d")}')
    add('int', '计提利息', lambda R: f'=ROUND(SUM({jk("open_int")})+SUMIFS({zj("int_base")},{zj("ym")},"<="&{R("ym")}),2)')
    for i, (key, *_r) in enumerate(cols):
        YJ_COLS[key] = get_column_letter(1 + i)
    for i, (key, label, f, fmt, param) in enumerate(cols):
        c = YJ_COLS[key]
        head(ws, 3, c, label)
        if param:
            helper(ws, 4, c, param)
        ws.column_dimensions[c].width = 11
        for t in range(N_MONTHS):
            row = YJ0 + t

            def R(k, rr=None, row=row):
                if rr is None:
                    rr = row
                elif rr < 0:
                    rr = row + rr
                return f'{YJ_COLS[k]}{rr}' if rr == 4 or rr == row or rr < 0 else f'${YJ_COLS[k]}${rr}'
            auto(ws, row, c, f(R), fmt)
    ws.freeze_panes = 'C5'


def yjc(key):
    return YJ_COLS[key]


# ===================================================================================== 转账分录 (hidden)
FL0 = 5


def _templates(r):
    """(字号, 摘要, gl, det, dr(key-fn), cr) — gl/det are text or formulas (starting with =); amounts are 月结 keys/expressions."""
    T = []
    a = lambda gl_det: SYS[gl_det]
    T += [('转-01', '本月销售（销售对账）', *a('ar'), 's_ar', None),
          ('转-01', '本月销售：不开票', *a('rev_no'), None, 's_no'),
          ('转-01', '本月销售：开票', *a('rev_inv'), None, 's_inv'),
          ('转-01', '本月销售：开票税点', *a('rev_tax'), None, 's_tax')]
    for k in range(1, N_MAP + 1):
        mr = MAP0 + k - 1
        A_, B_, C_ = (r.cell(JC, f'{c}{mr}') for c in 'ABC')
        T.append(('转-02', f'=IF({A_}="","","本月采购："&{A_})', f'=IF({A_}="","",IF({B_}="","{WIP}",{B_}&""))',
                  f'=IF({A_}="","",IF({B_}="","其他生产成本",{C_}&""))', f'p{k}', None))
    T.append(('转-02', '本月采购（采购入账）', *a('ap'), None, 'p_tot'))
    for j in range(1, N_COSTCAT + 1):
        cat = f'IFERROR(INDEX({r.sub("costlist")},{j})&"","")'
        T.append(('转-03', f'=IF({cat}="","","结转成本："&{cat})', f'=IF({cat}="","","{COGS}")', f'={cat}', f'cost{j}', None))
    for j in range(1, N_COSTCAT + 1):
        cat = f'IFERROR(INDEX({r.sub("costlist")},{j})&"","")'
        T.append(('转-03', f'=IF({cat}="","","结转成本："&{cat})', f'=IF({cat}="","","{WIP}")', f'={cat}', None, f'cost{j}'))
    T += [('转-04', '年度盘点：盘点库存－账面库存', *a('wip_adj'), 'MAX({adj},0)', 'MAX(-{adj},0)'),
          ('转-04', '年度盘点：盘点库存－账面库存', *a('cogs_adj'), 'MAX(-{adj},0)', 'MAX({adj},0)'),
          ('转-05', '计提本月工资（工资明细）', *a('wage_mfg'), 'w_mfg', None),
          ('转-05', '计提本月工资（工资明细）', *a('wage_adm'), 'w_adm', None),
          ('转-05', '计提本月工资（工资明细）', *a('wage_pay'), None, 'w_tot'),
          ('转-06', '计提折旧、摊销', *a('dep_mfg'), 'd_mfg', None),
          ('转-06', '计提折旧、摊销', *a('dep_adm'), 'd_adm', None),
          ('转-06', '计提折旧、摊销', *a('acc_dep'), None, 'd_fa'),
          ('转-06', '计提折旧、摊销', *a('acc_amort'), None, 'd_ia'),
          ('转-06', '计提折旧、摊销', *a('ltpe'), None, 'd_lt'),
          ('转-07', '资产入账（固定资产表）', *a('fa'), 'a_fa', None),
          ('转-07', '资产入账（固定资产表）', *a('ia'), 'a_ia', None),
          ('转-07', '资产入账（固定资产表）', *a('ltpe'), 'a_lt', None),
          ('转-07', '资产入账（固定资产表）', *a('fa_clear'), None, 'a_tot'),
          ('转-08', '资产处置（转销账面净值）', *a('acc_dep'), 'x_fa_d', None),
          ('转-08', '资产处置（转销账面净值）', *a('acc_amort'), 'x_ia_d', None),
          ('转-08', '资产处置（转销账面净值）', *a('disp_loss'), 'x_loss', None),
          ('转-08', '资产处置（转销账面净值）', *a('fa'), None, 'x_fa_c'),
          ('转-08', '资产处置（转销账面净值）', *a('ia'), None, 'x_ia_c'),
          ('转-08', '资产处置（转销账面净值）', *a('ltpe'), None, '{x_lt_c}-{x_lt_d}'),
          ('转-09', '计提借款利息', *a('int_exp'), 'int', None),
          ('转-09', '计提借款利息', *a('int_pay'), None, 'int')]
    return T


def _amt(expr, row):
    if expr is None:
        return '=0'
    if '{' in expr:
        return '=' + expr.format(**{k: f"'{YJ}'!${YJ_COLS[k]}${row}" for k in YJ_COLS})
    return f"='{YJ}'!${YJ_COLS[expr]}${row}"


def _fl(ws, r):
    ws.sheet_properties.tabColor = TAB_GRAY
    title(ws, '转账分录（每月自动转账凭证 转-01～转-09 的明细，隐藏）', 'M')
    heads(ws, 4, 'A', ['年月', '凭证字号', '摘要', '总帐科目', '明细科目', '借方', '贷方', '科目键', '凭证键', '累计', '行号', '行键', '月'])
    widths(ws, {'A': 8, 'B': 7, 'C': 28, 'D': 12, 'E': 14, 'F': 12, 'G': 12, 'H': 20, 'I': 16, 'J': 5, 'K': 5, 'L': 18, 'M': 5})
    T = _templates(r)
    row = FL0
    for t in range(N_MONTHS):
        yrow = YJ0 + t
        for (vno, memo, gl, det, dr, cr) in T:
            auto(ws, row, 'A', f"='{YJ}'!${YJ_COLS['ym']}${yrow}", INT)
            auto(ws, row, 'B', vno)
            auto(ws, row, 'C', memo)
            auto(ws, row, 'D', gl if gl else None)
            auto(ws, row, 'E', det if det else None)
            auto(ws, row, 'F', _amt(dr, yrow), MONEY)
            auto(ws, row, 'G', _amt(cr, yrow), MONEY)
            auto(ws, row, 'H', f'=IF(D{row}="","",D{row}&"|"&E{row})')
            auto(ws, row, 'I', f'=A{row}&"|"&B{row}')
            nz = f'IF(OR(F{row}<>0,G{row}<>0),1,0)'
            prev = f'IF(I{row}<>I{row - 1},0,J{row - 1})' if row > FL0 else '0'
            auto(ws, row, 'J', f'={prev}+{nz}', INT)
            auto(ws, row, 'K', f'=IF({nz}=1,J{row},"")', INT)
            auto(ws, row, 'L', f'=IF(K{row}="","",I{row}&"#"&K{row})')
            auto(ws, row, 'M', t, INT)
            row += 1
    ROWS['fl_last'] = row - 1
    last = row - 1
    for k, c in (('ym', 'A'), ('vno', 'B'), ('memo', 'C'), ('gl', 'D'), ('det', 'E'), ('dr', 'F'), ('cr', 'G'), ('key', 'H'),
                 ('vkey', 'I'), ('nzkey', 'L')):
        nm(f'fl_{k}', loc(FL, c, FL0, last))
    ws.freeze_panes = 'C5'


# ===================================================================================== 科目余额表
N_GL = 40                      # 科目表 总帐 slots (sorted by code)
K1 = 6                         # first row of section 1
K1_CASH = len(CASH_GL)
K1_LAST = K1 + K1_CASH + N_GL  # 待查 row
K1_TOT = K1_LAST + 1
K2 = K1_TOT + 3                # first row of section 2
N_DET = SUB1 - SUB0 + 1
N_ACC = ACC1 - ACC0 + 1
K2_LAST = K2 + N_DET + N_ACC - 1
ASSET_ITEMS = ['货币资金', '应收账款', '预付账款', '其他应收款', '存货', '固定资产', '无形资产', '长期待摊费用']


def km(col_, sec):
    """range of a 科目余额表 column for section 1 (总帐) or 2 (明细+账户)."""
    a, b = (K1, K1_LAST) if sec == 1 else (K2, K2_LAST)
    return nm(f'km{sec}_{col_}', loc(KM, col_, a, b))


def _km(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    zj, fl = r.zj, (lambda k: f'fl_{k}')
    title(ws, f'{CO} 科目余额表（年份、月份见首页）', 'K')
    note(ws, '上面是总帐科目（按代码排），下面是明细科目和各资金账户。数来自资金台帐（每行一张记账凭证）和每月自动转账凭证（销售、采购、成本结转、工资、折旧、利息）；期初＝开账余额（基础资料、期初余额、固定资产、借款、员工名册）。'
             '损益类科目的余额是本年累计（年底自动转进未分配利润）。合计行借方＝贷方才对；总帐右边「未选明细」不是 0 的，是资金台帐只选了科目没选明细。', 'K', height=48)
    ws.freeze_panes = 'C6'
    widths(ws, {'A': 7, 'B': 22, 'C': 4, 'D': 13, 'E': 13, 'F': 13, 'G': 13, 'H': 13, 'I': 13, 'J': 13, 'K': 13, 'L': 12})
    c = ws.cell(3, 1, '="期间："&选年&"年"&选月&"月（本年累计：1～"&选月&"月）"')
    c.font = F_SECTION
    for a, b, t in (('A', 'A', '代码'), ('B', 'B', '科目名称'), ('C', 'C', '方向'), ('D', 'E', '期初余额'), ('F', 'G', '本期发生额'),
                    ('H', 'I', '本年累计发生额'), ('J', 'K', '期末余额')):
        if a != b:
            ws.merge_cells(f'{a}4:{b}4')
            head(ws, 4, a, t); head(ws, 4, b, None)
            head(ws, 5, a, '借方'); head(ws, 5, b, '贷方')
        else:
            ws.merge_cells(f'{a}4:{a}5')
            head(ws, 4, a, t); head(ws, 5, a, None)
    head(ws, 4, 'L', '未选明细\n（期末）'); head(ws, 5, 'L', None)
    ws.merge_cells('L4:L5')
    hdr = ['类型', '总帐', '明细', '键', '属性', '报表项目', '损益', '开账余额', '年前净额', '本期借', '本期贷', '本年借', '本年贷',
           '期初净额', '期末净额', '年初净额'] + [f'{m}月净额' for m in range(1, 13)] + ['明细合计期末', '未选明细期末', '明细合计年初', '未选明细年初', '有明细']
    for i, h in enumerate(hdr):
        head(ws, 5, col('M') + i, h, helper=True)
    # ---- 开账特殊科目 (hidden, AU..AW)
    sp_rows = []
    gd = r.gd
    fa_open = lambda cat, expr: f'SUMPRODUCT({gd("open")},{expr},--({gd("cat")}="{cat}"))'
    specials = [('ar', f'SUM({r.pty("ar0")})'), ('ap', f'-SUM({r.pty("ap0")})'),
                ('fa', fa_open('固定资产', gd('cost'))), ('acc_dep', '-' + fa_open('固定资产', gd('base'))),
                ('ia', fa_open('无形资产', gd('cost'))), ('acc_amort', '-' + fa_open('无形资产', gd('base'))),
                ('ltpe', fa_open('长期待摊费用', f'{gd("cost")}-{gd("base")}')),
                ('st_loan', f'-SUMIFS({r.jk("open")},{r.jk("kind")},"短期借款")'), ('lt_loan', f'-SUMIFS({r.jk("open")},{r.jk("kind")},"长期借款")'),
                ('wage_pay', f'-SUM({r.yg("open_pub")})-SUM({r.yg("open_pri")})')]
    head(ws, 5, 'AU', '开账特殊科目', helper=True); head(ws, 5, 'AV', '总帐', helper=True); head(ws, 5, 'AW', '金额', helper=True)
    for i, (k, f) in enumerate(specials):
        rr = 6 + i
        gl, det = SYS[k]
        helper(ws, rr, 'AU', f'{gl}|{det}'); helper(ws, rr, 'AV', gl); helper(ws, rr, 'AW', f'={f}', MONEY)
        sp_rows.append(rr)
    rr_re = 6 + len(specials)
    gl, det = SYS['re']
    helper(ws, rr_re, 'AU', f'{gl}|{det}'); helper(ws, rr_re, 'AV', gl)
    helper(ws, rr_re, 'AW', f'=-(SUM({r.acc("open")})+SUM({r.qc("dr")})-SUM({r.qc("cr")})+SUM(AW6:AW{rr_re - 1}))', MONEY)
    sp_last = rr_re
    sp_key, sp_gl, sp_amt = (f'$AU$6:$AU${sp_last}', f'$AV$6:$AV${sp_last}', f'$AW$6:$AW${sp_last}')
    helper(ws, sp_last + 2, 'AU', '以前年度损益'); helper(ws, sp_last + 2, 'AW', f'=SUMIFS($U${K1}:$U${K1_LAST},$S${K1}:$S${K1_LAST},1)', MONEY)
    PY = f'$AW${sp_last + 2}'
    nm('开账未分配利润', f"'{KM}'!$AW${rr_re}")
    for c in ['AU', 'AV', 'AW']:
        ws.column_dimensions[c].hidden = True

    # ---- per-row formulas
    ym_now = f',{zj("ym")},本月'
    ym_year = f',{zj("ym")},c_ge,{zj("ym")},c_le'
    ym_before = f',{zj("ym")},c_lty'
    fym_now, fym_year, fym_before = ',fl_ym,本月', ',fl_ym,c_ge,fl_ym,c_le', ',fl_ym,c_lty'
    re_key = f'{SYS["re"][0]}|{SYS["re"][1]}'

    def common(row, typ):
        """Z..AB and display D..K from T..Y."""
        if typ == 'G':
            re_adj = f'IF($N{row}="{SYS["re"][0]}",{PY},0)'
        elif typ == 'D':
            re_adj = f'IF($P{row}="{re_key}",{PY},0)'
        else:
            re_adj = '0'
        helper(ws, row, 'AB', f'=IF($S{row}=1,0,$T{row}+$U{row}+{re_adj})', MONEY)
        helper(ws, row, 'Z', f'=IF($S{row}=1,0,$AB{row})+($X{row}-$Y{row})-($V{row}-$W{row})', MONEY)
        helper(ws, row, 'AA', f'=$Z{row}+$V{row}-$W{row}', MONEY)
        blank = f'$B{row}=""'
        auto(ws, row, 'C', f'=IF({blank},"",IF($S{row}=1,IF($Q{row}="收入","贷","借"),IF(ISNUMBER(MATCH($R{row},{arr(ASSET_ITEMS)},0)),"借","贷")))')
        for c_, f in (('D', f'MAX($Z{row},0)'), ('E', f'MAX(-$Z{row},0)'), ('F', f'$V{row}'), ('G', f'$W{row}'), ('H', f'$X{row}'),
                      ('I', f'$Y{row}'), ('J', f'MAX($AA{row},0)'), ('K', f'MAX(-$AA{row},0)')):
            auto(ws, row, c_, f'=IF({blank},0,{f})', MONEY)

    # section 1: 总帐
    gl_net = lambda crit, fcrit: (f'SUMIFS({zj("inc")},{zj("acct_gl")},$N{{row}}{crit})+SUMIFS({zj("out")},{zj("peer_gl")},$N{{row}}{crit})'
                                  f'+SUMIFS({fl("dr")},{fl("gl")},$N{{row}}{fcrit})',
                                  f'SUMIFS({zj("out")},{zj("acct_gl")},$N{{row}}{crit})+SUMIFS({zj("inc")},{zj("peer_gl")},$N{{row}}{crit})'
                                  f'+SUMIFS({fl("cr")},{fl("gl")},$N{{row}}{fcrit})')
    for i in range(K1_LAST - K1 + 1):
        row = K1 + i
        if i < K1_CASH:
            code_, gl = CASH_GL[i]
            helper(ws, row, 'M', '总'); helper(ws, row, 'N', gl); helper(ws, row, 'O', ''); helper(ws, row, 'P', '')
            helper(ws, row, 'Q', ''); helper(ws, row, 'R', '货币资金'); helper(ws, row, 'S', 0, INT)
            auto(ws, row, 'A', code_); auto(ws, row, 'B', gl)
        elif row < K1_LAST:
            k = i - K1_CASH + 1
            pos = f'MATCH(SMALL({r.sub("glcode")},{k}),{r.sub("glcode")},0)'
            helper(ws, row, 'M', '总')
            helper(ws, row, 'N', f'=IFERROR(INDEX({r.sub("gl")},{pos})&"","")')
            helper(ws, row, 'O', ''); helper(ws, row, 'P', '')
            helper(ws, row, 'Q', f'=IF($N{row}="","",IFERROR(INDEX({r.sub("attr")},{pos})&"",""))')
            helper(ws, row, 'R', f'=IF($N{row}="","",IFERROR(INDEX({r.sub("item_u")},{pos})&"",""))')
            helper(ws, row, 'S', f'=IF($R{row}="损益",1,0)', INT)
            auto(ws, row, 'A', f'=IF($N{row}="","",IFERROR(INDEX({r.sub("code")},{pos})&"",""))')
            auto(ws, row, 'B', f'=$N{row}')
        else:
            gl = SYS['pending'][0]
            helper(ws, row, 'M', '总'); helper(ws, row, 'N', gl); helper(ws, row, 'O', ''); helper(ws, row, 'P', '')
            helper(ws, row, 'Q', ''); helper(ws, row, 'R', '其他应收款'); helper(ws, row, 'S', 0, INT)
            auto(ws, row, 'A', '9999'); auto(ws, row, 'B', '待查（资金台帐科目没选对）')
        g = f'$N{row}=""'
        dr_f, cr_f = gl_net(ym_now, fym_now)
        helper(ws, row, 'T', f'=IF({g},0,SUMIFS({r.qc("dr")},{r.qc("gl")},$N{row})-SUMIFS({r.qc("cr")},{r.qc("gl")},$N{row})'
                             f'+SUMIFS({sp_amt},{sp_gl},$N{row})+SUMIFS({r.acc("open")},{r.acc("gl")},$N{row}))', MONEY)
        dr_b, cr_b = gl_net(ym_before, fym_before)
        helper(ws, row, 'U', f'=IF({g},0,{dr_b.format(row=row)}-({cr_b.format(row=row)}))', MONEY)
        helper(ws, row, 'V', f'=IF({g},0,{dr_f.format(row=row)})', MONEY)
        helper(ws, row, 'W', f'=IF({g},0,{cr_f.format(row=row)})', MONEY)
        dr_y, cr_y = gl_net(ym_year, fym_year)
        helper(ws, row, 'X', f'=IF({g},0,{dr_y.format(row=row)})', MONEY)
        helper(ws, row, 'Y', f'=IF({g},0,{cr_y.format(row=row)})', MONEY)
        common(row, 'G')
        helper(ws, row, 'AO', f'=SUMIFS({km("AA", 2)},{km("N", 2)},$N{row})', MONEY)
        helper(ws, row, 'AP', f'=$AA{row}-$AO{row}', MONEY)
        helper(ws, row, 'AQ', f'=SUMIFS({km("AB", 2)},{km("N", 2)},$N{row})', MONEY)
        helper(ws, row, 'AR', f'=$AB{row}-$AQ{row}', MONEY)
        cash = arr([g for _c, g in CASH_GL])
        helper(ws, row, 'AS', f'=IF(OR($N{row}="",$N{row}="{SYS["pending"][0]}",ISNUMBER(MATCH($N{row},{cash},0))),0,'
                              f'SUMPRODUCT(({r.sub("gl")}=$N{row})*({r.sub("det")}<>"")))', INT)
        auto(ws, row, 'L', f'=IF(OR($AS{row}=0,ABS($AP{row})<0.005),0,$AP{row})', MONEY)
    cf_bad(ws, f'L{K1}:L{K1_LAST}', f'ABS($L{K1})>=0.005')
    total(ws, K1_TOT, 'A'); total(ws, K1_TOT, 'B', '合计'); total(ws, K1_TOT, 'C')
    for c_ in 'DEFGHIJK':
        total(ws, K1_TOT, c_, f'=SUM({c_}{K1}:{c_}{K1_LAST})', MONEY)
    plain(ws, K1_TOT + 1, 'B', '核对：借方－贷方（应为 0）')
    for a, b in (('D', 'E'), ('F', 'G'), ('H', 'I'), ('J', 'K')):
        auto(ws, K1_TOT + 1, a, f'=ROUND({a}{K1_TOT}-{b}{K1_TOT},2)', MONEY)
    cf_bad(ws, f'D{K1_TOT + 1}:J{K1_TOT + 1}', f'AND(ISNUMBER(D{K1_TOT + 1}),ABS(D{K1_TOT + 1})>=0.01)')
    ROWS['km_check'] = K1_TOT + 1
    # section 2: 明细 + 资金账户
    section(ws, K2 - 1, '明细科目、资金账户')
    # helper: k-th 科目表 row that has a 明细 (hidden BA/BB)
    head(ws, K2 - 1, 'BA', '有明细', helper=True); head(ws, K2 - 1, 'BB', '序', helper=True)
    for i in range(1, N_DET + 1):
        hr = K2 + i - 1
        helper(ws, hr, 'BA', f'=IF(INDEX({r.sub("det")},{i})&""="",0,IF(INDEX({r.sub("gl")},{i})&""="",0,1))', INT)
        helper(ws, hr, 'BB', f'=IF(BA{hr}=0,"",SUM($BA${K2}:BA{hr}))', INT)
    for c_ in ('BA', 'BB'):
        ws.column_dimensions[c_].hidden = True
    pk_net = lambda crit, fcrit: (f'SUMIFS({zj("out")},{zj("peer_key")},$P{{row}}{crit})+SUMIFS({fl("dr")},{fl("key")},$P{{row}}{fcrit})',
                                  f'SUMIFS({zj("inc")},{zj("peer_key")},$P{{row}}{crit})+SUMIFS({fl("cr")},{fl("key")},$P{{row}}{fcrit})')
    ak_net = lambda crit: (f'SUMIFS({zj("inc")},{zj("acct_key")},$P{{row}}{crit})+SUMIFS({zj("out")},{zj("peer_key")},$P{{row}}{crit})',
                           f'SUMIFS({zj("out")},{zj("acct_key")},$P{{row}}{crit})+SUMIFS({zj("inc")},{zj("peer_key")},$P{{row}}{crit})')
    for i in range(N_DET + N_ACC):
        row = K2 + i
        g = f'$P{row}=""'
        if i < N_DET:
            k = i + 1
            pos = f'MATCH({k},$BB${K2}:$BB${K2 + N_DET - 1},0)'
            helper(ws, row, 'M', '明')
            helper(ws, row, 'N', f'=IFERROR(INDEX({r.sub("gl")},{pos})&"","")')
            helper(ws, row, 'O', f'=IFERROR(INDEX({r.sub("det")},{pos})&"","")')
            helper(ws, row, 'P', f'=IF($N{row}="","",$N{row}&"|"&$O{row})')
            helper(ws, row, 'Q', f'=IFERROR(INDEX({r.sub("attr")},{pos})&"","")')
            helper(ws, row, 'R', f'=IFERROR(INDEX({r.sub("item_u")},{pos})&"","")')
            helper(ws, row, 'S', f'=IF($R{row}="损益",1,0)', INT)
            auto(ws, row, 'A', f'=IF($N{row}="","",IFERROR(INDEX({r.sub("code")},{pos})&"",""))')
            auto(ws, row, 'B', f'=IF($N{row}="","",$N{row}&"－"&$O{row})')
            helper(ws, row, 'T', f'=IF({g},0,SUMIFS({r.qc("dr")},{r.qc("key")},$P{row})-SUMIFS({r.qc("cr")},{r.qc("key")},$P{row})+SUMIFS({sp_amt},{sp_key},$P{row}))', MONEY)
            net = pk_net
            dr_b, cr_b = net(ym_before, fym_before)
            dr_f, cr_f = net(ym_now, fym_now)
            dr_y, cr_y = net(ym_year, fym_year)
            typ = 'D'
            for m in range(1, 13):
                c_ = get_column_letter(col('AC') + m - 1)
                crit = f',{zj("ym")},选年*100+{m}'
                d_, c2 = net(crit, f',fl_ym,选年*100+{m}')
                helper(ws, row, c_, f'=IF($S{row}<>1,0,{d_.format(row=row)}-({c2.format(row=row)}))', MONEY)
        else:
            k = i - N_DET + 1
            a_ = f'INDEX({r.acc("name")},{k})&""'
            helper(ws, row, 'M', '户')
            helper(ws, row, 'N', f'=IF({a_}="","",INDEX({r.acc("gl")},{k})&"")')
            helper(ws, row, 'O', f'={a_}')
            helper(ws, row, 'P', f'=IF($N{row}="","",$N{row}&"|"&$O{row})')
            helper(ws, row, 'Q', '')
            helper(ws, row, 'R', f'=IF($N{row}="","",IF(INDEX({r.acc("type")},{k})&""="个人代付","其他应付款","货币资金"))')
            helper(ws, row, 'S', 0, INT)
            codes = {g_: c_ for c_, g_ in CASH_GL}
            auto(ws, row, 'A', f'=IF($N{row}="","",IF($N{row}="银行存款","{codes["银行存款"]}",IF($N{row}="库存现金","{codes["库存现金"]}",'
                               f'IF($N{row}="其他货币资金","{codes["其他货币资金"]}","2241"))))')
            auto(ws, row, 'B', f'=IF($N{row}="","",$N{row}&"－"&$O{row})')
            helper(ws, row, 'T', f'=IF({g},0,N(INDEX({r.acc("open")},{k})))', MONEY)
            dr_b, cr_b = ak_net(ym_before)
            dr_f, cr_f = ak_net(ym_now)
            dr_y, cr_y = ak_net(ym_year)
            typ = 'A'
            for m in range(1, 13):
                helper(ws, row, get_column_letter(col('AC') + m - 1), 0, MONEY)
        helper(ws, row, 'U', f'=IF({g},0,{dr_b.format(row=row)}-({cr_b.format(row=row)}))', MONEY)
        helper(ws, row, 'V', f'=IF({g},0,{dr_f.format(row=row)})', MONEY)
        helper(ws, row, 'W', f'=IF({g},0,{cr_f.format(row=row)})', MONEY)
        helper(ws, row, 'X', f'=IF({g},0,{dr_y.format(row=row)})', MONEY)
        helper(ws, row, 'Y', f'=IF({g},0,{cr_y.format(row=row)})', MONEY)
        common(row, typ)
    for c_ in range(col('M'), col('AS') + 1):
        ws.column_dimensions[get_column_letter(c_)].hidden = True
    # names used by other sheets
    for sec in (1, 2):
        for c_ in ('N', 'P', 'Q', 'R', 'S', 'U', 'Z', 'AA', 'AB', 'AP', 'AR', 'V', 'W', 'X', 'Y'):
            km(c_, sec)
    for m in range(1, 13):
        km(get_column_letter(col('AC') + m - 1), 2)
    ROWS['km_tot'] = K1_TOT


def km_month(m):
    return f'km2_{get_column_letter(col("AC") + m - 1)}'


# ===================================================================================== 资产负债表
def _bs(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    ws.sheet_view.showGridLines = False
    title(ws, f'{CO} 资产负债表（小企业会计准则格式；日期见首页）', 'H')
    note(ws, '期末余额＝首页所选月份的月末，年初余额＝那一年 1 月 1 日（开账晚于年初的，是开账余额）。数来自科目余额表：应收、应付按每个客户、供应商分开，欠我们的放应收账款、多收的放预收账款（应付同理）；'
             '其他应收款、其他应付款按每个明细分正负；未分配利润含本年利润。最下面核对应为 0。', 'H', height=48)
    widths(ws, {'A': 30, 'B': 5, 'C': 15, 'D': 15, 'E': 30, 'F': 5, 'G': 15, 'H': 15})
    c = ws.cell(3, 1, '="编制单位："&公司名')
    c.font = F_PLAIN
    c = ws.cell(3, 5, '=TEXT(月末,"yyyy年m月d日")&"　　单位：元"')
    c.font = F_PLAIN
    heads(ws, 4, 'A', ['资产', '行次', '期末余额', '年初余额', '负债和所有者权益', '行次', '期末余额', '年初余额'])
    S1 = lambda c_: km(c_, 1)
    S2 = lambda c_: km(c_, 2)

    def item(name, bal):          # bal: 'AA' (期末) or 'AB' (年初)
        return f'SUMIFS({S1(bal)},{S1("R")},"{name}")'

    def pool(sign, bal, rem):
        op = '">0"' if sign > 0 else '"<0"'
        parts = []
        for it in ('其他应收款', '其他应付款'):
            parts.append(f'SUMIFS({S2(bal)},{S2("R")},"{it}",{S2(bal)},{op})')
            parts.append(f'SUMIFS({S1(rem)},{S1("R")},"{it}",{S1(rem)},{op})')
        s = '+'.join(parts)
        return s if sign > 0 else f'-({s})'

    def party(kind, part, when):
        """kind ys/yf; part pos/neg/all; when end/start — cells on 应收/应付汇总表."""
        return f"'{YS if kind == 'ys' else YF}'!{ROWS[f'{kind}_{part}_{when}']}"

    L = {}
    left = [('流动资产：', None, None), ('货币资金', 1, lambda b: item('货币资金', b)),
            ('应收账款', 2, lambda b: f"{party('ys', 'pos', 'end' if b == 'AA' else 'start')}+({item('应收账款', b)}-{party('ys', 'all', 'end' if b == 'AA' else 'start')})"),
            ('预付账款', 3, lambda b: f"-{party('yf', 'neg', 'end' if b == 'AA' else 'start')}+{item('预付账款', b)}"),
            ('其他应收款', 4, lambda b: pool(1, b, 'AP' if b == 'AA' else 'AR')),
            ('存货', 5, lambda b: item('存货', b)),
            ('流动资产合计', 6, 'sum:1-5'),
            ('非流动资产：', None, None),
            ('固定资产原价', 7, lambda b: item('固定资产', b)),
            ('减：累计折旧', 8, lambda b: f'-{item("累计折旧", b)}'),
            ('固定资产账面价值', 9, 'diff:7-8'),
            ('无形资产', 10, lambda b: f'{item("无形资产", b)}+{item("累计摊销", b)}'),
            ('长期待摊费用', 11, lambda b: item('长期待摊费用', b)),
            ('非流动资产合计', 12, 'sum:9,10,11'),
            ('资产总计', 13, 'sum:6,12')]
    right = [('流动负债：', None, None), ('短期借款', 14, lambda b: f'-{item("短期借款", b)}'),
             ('应付账款', 15, lambda b: f"{party('yf', 'pos', 'end' if b == 'AA' else 'start')}+(-{item('应付账款', b)}-{party('yf', 'all', 'end' if b == 'AA' else 'start')})"),
             ('预收账款', 16, lambda b: f"-{party('ys', 'neg', 'end' if b == 'AA' else 'start')}-{item('预收账款', b)}"),
             ('应付职工薪酬', 17, lambda b: f'-{item("应付职工薪酬", b)}'),
             ('应交税费', 18, lambda b: f'-{item("应交税费", b)}'),
             ('应付利息', 19, lambda b: f'-{item("应付利息", b)}'),
             ('其他应付款', 20, lambda b: pool(-1, b, 'AP' if b == 'AA' else 'AR')),
             ('一年内到期的非流动负债', 21, lambda b: f"'{JKB}'!{ROWS['jk_due_end' if b == 'AA' else 'jk_due_start']}"),
             ('流动负债合计', 22, 'sum:14-21'),
             ('非流动负债：', None, None),
             ('长期借款', 23, lambda b: f"-{item('长期借款', b)}-'{JKB}'!{ROWS['jk_due_end' if b == 'AA' else 'jk_due_start']}"),
             ('非流动负债合计', 24, 'sum:23'),
             ('负债合计', 25, 'sum:22,24'),
             ('所有者权益：', None, None),
             ('实收资本', 26, lambda b: f'-{item("实收资本", b)}'),
             ('资本公积', 27, lambda b: f'-{item("资本公积", b)}'),
             ('盈余公积', 28, lambda b: f'-{item("盈余公积", b)}'),
             ('未分配利润', 29, lambda b: f'-{item("未分配利润", b)}' + (f'-SUMIFS({S1("AA")},{S1("S")},1)' if b == 'AA' else '')),
             ('所有者权益合计', 30, 'sum:26-29'),
             ('负债和所有者权益总计', 31, 'sum:25,30')]

    def fill(side, c_lab, c_no, c_end, c_start, row0):
        row = row0
        for lab, no, f in side:
            is_total = isinstance(f, str)
            if no is None:
                c = plain(ws, row, c_lab, lab); c.font = F_SECTION
                plain(ws, row, c_no); plain(ws, row, c_end); plain(ws, row, c_start)
            else:
                put = total if is_total else auto
                (total if is_total else plain)(ws, row, c_lab, ('　' if not is_total else '') + lab)
                put(ws, row, c_no, no, INT)
                L[no] = row
                for c_, b in ((c_end, 'AA'), (c_start, 'AB')):
                    if is_total:
                        kind, spec = f.split(':')
                        if kind == 'sum':
                            refs = []
                            for part in spec.split(','):
                                if '-' in part:
                                    a_, b_ = map(int, part.split('-'))
                                    refs += [f'{c_}{L[x]}' for x in range(a_, b_ + 1)]
                                else:
                                    refs.append(f'{c_}{L[int(part)]}')
                            put(ws, row, c_, '=' + '+'.join(refs), MONEY)
                        else:
                            a_, b_ = map(int, spec.split('-'))
                            put(ws, row, c_, f'={c_}{L[a_]}-{c_}{L[b_]}', MONEY)
                    else:
                        put(ws, row, c_, f'=ROUND({f(b)},2)', MONEY)
            row += 1
        return row

    end_l = fill(left, 'A', 'B', 'C', 'D', 5)
    end_r = fill(right, 'E', 'F', 'G', 'H', 5)
    last = max(end_l, end_r) + 1
    ws.merge_cells(f'A{last}:B{last}'); ws.merge_cells(f'A{last + 1}:B{last + 1}')
    plain(ws, last, 'A', '核对：资产总计－负债和所有者权益总计（应为 0）')
    auto(ws, last, 'C', f'=ROUND(C{L[13]}-G{L[31]},2)', MONEY)
    auto(ws, last, 'D', f'=ROUND(D{L[13]}-H{L[31]},2)', MONEY)
    cf_bad(ws, f'C{last}:D{last}', f'ABS(C{last})>=0.01')
    ROWS['bs_check'] = last
    ROWS['bs_rows'] = dict(L)
    plain(ws, last + 1, 'A', '其中：待查（资金台帐科目没选对，算在其他应收／应付款）')
    auto(ws, last + 1, 'C', f"=SUMIFS({S1('AA')},{S1('N')},\"{SYS['pending'][0]}\")", MONEY)
    cf_bad(ws, f'C{last + 1}', f'ABS(C{last + 1})>=0.01')
    ROWS['bs_pending'] = last + 1


# ===================================================================================== 现金流量表
CF_LINES = [('一、经营活动产生的现金流量：', None, None),
            ('销售产成品、商品、提供劳务收到的现金', 1, ('销售', 'net', 1)),
            ('收到其他与经营活动有关的现金', 2, ('其他经营', 'in', 1)),
            ('购买原材料、商品、接受劳务支付的现金', 3, ('采购', 'net', -1)),
            ('支付的职工薪酬', 4, ('薪酬', 'net', -1)),
            ('支付的税费', 5, ('税费', 'net', -1)),
            ('支付其他与经营活动有关的现金', 6, ('其他经营', 'out', -1)),
            ('经营活动产生的现金流量净额', 7, '1+2-3-4-5-6'),
            ('二、投资活动产生的现金流量：', None, None),
            ('收回短期投资、长期债券投资和长期股权投资收到的现金', 8, None),
            ('取得投资收益收到的现金', 9, None),
            ('处置固定资产、无形资产和其他非流动资产收回的现金净额', 10, ('资产', 'in', 1)),
            ('短期投资、长期债券投资和长期股权投资支付的现金', 11, None),
            ('购建固定资产、无形资产和其他非流动资产支付的现金', 12, ('资产', 'out', -1)),
            ('投资活动产生的现金流量净额', 13, '8+9+10-11-12'),
            ('三、筹资活动产生的现金流量：', None, None),
            ('取得借款收到的现金', 14, ('借款', 'in', 1)),
            ('吸收投资者投资收到的现金', 15, ('投资', 'in', 1)),
            ('偿还借款本金支付的现金', 16, ('借款', 'out', -1)),
            ('偿还借款利息支付的现金', 17, ('利息', 'net', -1)),
            ('分配利润支付的现金', 18, ('投资', 'out', -1)),
            ('筹资活动产生的现金流量净额', 19, '14+15-16-17-18'),
            ('四、现金净增加额', 20, '7+13+19'),
            ('加：期初现金余额', 21, 'open'),
            ('五、期末现金余额', 22, '20+21')]


def _cf(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    zj = r.zj
    title(ws, f'{CO} 现金流量表（直接法，小企业会计准则格式；年份、月份见首页）', 'Q')
    note(ws, '现金＝银行、现金、微信、支付宝账户（个人代付账户不算现金）。资金台帐每一行按科目表的「现金流量」归类（例如收客户货款＝销售、付供应商＝采购、发工资＝薪酬、借款＝筹资）；'
             '自己账户之间的转账不算。最下面核对：期末现金余额应等于资产负债表的货币资金。右边是 1～12 月。', 'Q', height=48)
    widths(ws, {'A': 46, 'B': 5, 'C': 14, 'D': 14, 'E': 2})
    for m in range(12):
        ws.column_dimensions[get_column_letter(6 + m)].width = 12
    ws.freeze_panes = 'C5'
    c = ws.cell(3, 1, '="编制单位："&公司名&"　　"&选年&"年"&选月&"月　　单位：元"')
    c.font = F_PLAIN
    heads(ws, 4, 'A', ['项目', '行次', '本月金额', '本年累计金额'])
    for m in range(1, 13):
        h = head(ws, 4, 5 + m, m); h.number_format = MONTH_HDR
    cols = [('C', f',{zj("ym")},本月'), ('D', f',{zj("ym")},c_ge,{zj("ym")},c_le')] + \
           [(get_column_letter(5 + m), f',{zj("ym")},选年*100+{m}') for m in range(1, 13)]
    L = {}
    row = 5
    for lab, no, spec in CF_LINES:
        if no is None:
            c = plain(ws, row, 'A', lab); c.font = F_SECTION
            row += 1
            continue
        is_total = isinstance(spec, str)
        (total if is_total else plain)(ws, row, 'A', ('' if is_total else '　') + lab)
        (total if is_total else auto)(ws, row, 'B', no, INT)
        L[no] = row
        for c_, crit in cols:
            put = total if is_total else auto
            if spec is None:
                put(ws, row, c_, 0, MONEY)
            elif spec == 'open':
                cash0 = f'SUMIFS({km("AB", 1)},{km("R", 1)},"货币资金")'
                if c_ == 'C':
                    f = f'={cash0}+SUMIFS({zj("cash")},{zj("ym")},c_ge,{zj("ym")},c_lt)'
                elif c_ == 'D':
                    f = f'={cash0}'
                else:
                    m = col(c_) - 5
                    f = f'={cash0}' + (f'+SUMIFS({zj("cash")},{zj("ym")},c_ge,{zj("ym")},"<"&(选年*100+{m}))' if m > 1 else '')
                put(ws, row, c_, f, MONEY)
            elif is_total:
                toks = []
                num = ''
                for ch in spec + ' ':
                    if ch.isdigit():
                        num += ch
                    else:
                        if num:
                            toks.append(f'{c_}{L[int(num)]}')
                            num = ''
                        if ch.strip():
                            toks.append(ch)
                put(ws, row, c_, '=' + ''.join(toks), MONEY)
            else:
                cat, kind, sign = spec
                base = f'{zj("cash")},{zj("cf")},"{cat}"{crit}'
                if kind == 'net':
                    f = f'SUMIFS({base})'
                elif kind == 'in':
                    f = f'SUMIFS({base},{zj("cash")},">0")'
                else:
                    f = f'SUMIFS({base},{zj("cash")},"<0")'
                put(ws, row, c_, f'={"-" if sign < 0 else ""}{f}', MONEY)
        row += 1
    plain(ws, row + 1, 'A', '核对：资产负债表货币资金（期末）－期末现金余额（应为 0）')
    auto(ws, row + 1, 'C', f"=ROUND(SUMIFS({km('AA', 1)},{km('R', 1)},\"货币资金\")-C{L[22]},2)", MONEY)
    cf_bad(ws, f'C{row + 1}', f'ABS(C{row + 1})>=0.01')
    ROWS['cf_check'] = row + 1
    ROWS['cf_rows'] = dict(L)


# ===================================================================================== 记账凭证
N_VLINE = 12
N_VDIR = 400


def _pz(ws, r):
    ws.sheet_properties.tabColor = TAB_GREEN
    ws.sheet_view.showGridLines = False
    zj = r.zj
    title(ws, f'{CO} 记账凭证（选年月、凭证号，可以直接打印）', 'F', height=28)
    note(ws, '资金台帐每一行是一张凭证（记-001 起按月编号；资金台帐填了凭证号的，同号几行合成一张）；每月自动生成转账凭证：转-01 销售、转-02 采购、转-03 结转成本、'
             '转-04 盘点差异、转-05 计提工资、转-06 折旧摊销、转-07 资产入账、转-08 资产处置、转-09 计提利息。下面的「本月凭证目录」列出这个月所有凭证。', 'F', height=48)
    widths(ws, {'A': 30, 'B': 14, 'C': 18, 'D': 15, 'E': 15, 'F': 14})
    plain(ws, 3, 'A', '年份、月份、凭证号（淡黄格可改）')
    inp(ws, 3, 'B', '=选年', INT); inp(ws, 3, 'C', '=选月', INT); inp(ws, 3, 'D', '记-001')
    dv_list(ws, '1,2,3,4,5,6,7,8,9,10,11,12', 'C3')
    dv_list(ws, '=L_凭证', 'D3').showErrorMessage = False
    c = ws.cell(5, 1, '记　账　凭　证')
    c.font = Font(name=FONT, size=16, bold=True); c.alignment = Alignment(horizontal='center')
    ws.merge_cells('A5:E5')
    ym, key = '($B$3*100+$C$3)', '($B$3*100+$C$3)&"|"&$D$3'
    is_j = 'LEFT($D$3,1)="记"'
    # hidden helpers: up to 6 资金台帐 rows of this voucher (H5:H10)
    head(ws, 4, 'H', '资金台帐行', helper=True)
    for i in range(6):            # 凭证键 = 年月|凭证号#第几行 (no INDEX:INDEX ranges: they fail through an external link)
        hr = 5 + i
        helper(ws, hr, 'H', f'=IF({is_j},IFERROR(MATCH({key}&"#{i + 1}",{zj("vkey")},0),""),"")', INT)
    ws.column_dimensions['H'].hidden = True
    plain(ws, 6, 'A', '="单位："&公司名')
    plain(ws, 6, 'B', '="日期："&IF($H$5<>"",TEXT(INDEX(' + zj('date') + ',$H$5),"yyyy-mm-dd"),TEXT(EOMONTH(DATE($B$3,$C$3,1),0),"yyyy-mm-dd"))')
    plain(ws, 6, 'D', '="凭证号："&$D$3')
    plain(ws, 6, 'E', '=IF($H$5="","附件：","原始凭证号："&INDEX(' + zj('voucher') + ',$H$5)&"")')
    heads(ws, 7, 'A', ['摘要', '总账科目', '明细科目', '借方金额', '贷方金额'])
    for i in range(1, N_VLINE + 1):
        row = 7 + i
        h = f'$H${5 + (i - 1) // 2}'
        debit_line = (i % 2 == 1)
        ix = lambda k: f'INDEX({zj(k)},{h})'
        net = f'(N({ix("inc")})-N({ix("out")}))'
        if debit_line:
            gl_j = f'IF({net}>0,{ix("acct_gl")},{ix("peer_gl")})'
            det_j = f'IF({net}>0,{ix("acct")},{ix("peer_det")})'
        else:
            gl_j = f'IF({net}>0,{ix("peer_gl")},{ix("acct_gl")})'
            det_j = f'IF({net}>0,{ix("peer_det")},{ix("acct")})'
        zpos = f'MATCH({key}&"#"&{i},fl_nzkey,0)'
        zx = lambda k: f'INDEX(fl_{k},{zpos})'
        jcond = f'AND({is_j},{h}<>"")'
        plain(ws, row, 'A', f'=IF({jcond},{ix("memo")}&"",IFERROR({zx("memo")}&"",""))', wrap=True)
        plain(ws, row, 'B', f'=IF({jcond},{gl_j}&"",IFERROR({zx("gl")}&"",""))')
        plain(ws, row, 'C', f'=IF({jcond},{det_j}&"",IFERROR({zx("det")}&"",""))')
        if debit_line:
            plain(ws, row, 'D', f'=IF({jcond},ABS({net}),IFERROR({zx("dr")},0))', MONEY)
            plain(ws, row, 'E', f'=IF({jcond},0,IFERROR({zx("cr")},0))', MONEY)
        else:
            plain(ws, row, 'D', f'=IF({jcond},0,IFERROR({zx("dr")},0))', MONEY)
            plain(ws, row, 'E', f'=IF({jcond},ABS({net}),IFERROR({zx("cr")},0))', MONEY)
        ws.row_dimensions[row].height = 20
    tr = 8 + N_VLINE
    total(ws, tr, 'A', '合计'); total(ws, tr, 'B'); total(ws, tr, 'C')
    total(ws, tr, 'D', f'=SUM(D8:D{tr - 1})', MONEY); total(ws, tr, 'E', f'=SUM(E8:E{tr - 1})', MONEY)
    plain(ws, tr + 1, 'A', '="制单："&制单人'); plain(ws, tr + 1, 'B', '="审核："&审核人'); plain(ws, tr + 1, 'C', '记账：')
    c = ws.cell(tr + 2, 1, f'=IF(AND($D${tr}=0,$E${tr}=0),"这个月没有这张凭证（看下面的凭证目录）",IF(ROUND($D${tr}-$E${tr},2)<>0,"借贷不平，请检查",""))')
    c.font = F_WARN
    # ---- 本月凭证目录
    d0 = tr + 4
    section(ws, d0, '="本月凭证目录："&$B$3&"年"&$C$3&"月（转账凭证在前，资金台帐的记账凭证在后）"')
    heads(ws, d0 + 1, 'A', ['摘要', '凭证号', '日期', '金额', '账户／科目'])
    row = d0 + 2
    for v in range(1, 10):
        vno = f'转-{v:02d}'
        vk = f'{ym}&"|{vno}"'
        tot = f'SUMIFS(fl_dr,fl_vkey,{vk})'
        auto(ws, row, 'A', f'=IF({tot}=0,"",INDEX(fl_memo,MATCH({vk},fl_vkey,0))&"")')
        auto(ws, row, 'B', f'=IF({tot}=0,"","{vno}")')
        auto(ws, row, 'C', f'=IF({tot}=0,"",EOMONTH(DATE($B$3,$C$3,1),0))', DATE)
        auto(ws, row, 'D', f'={tot}', MONEY)
        auto(ws, row, 'E', '')
        helper(ws, row, 'G', vno)
        row += 1
    head(ws, d0 + 1, 'G', '下拉', helper=True)
    for k in range(1, N_VDIR + 1):
        p = f'MATCH({ym}&"-"&{k},{zj("mseq")},0)'
        ix = lambda kk: f'INDEX({zj(kk)},{p})'
        auto(ws, row, 'A', f'=IFERROR({ix("memo")}&"","")')
        auto(ws, row, 'B', f'=IFERROR({ix("vno")}&"","")')
        auto(ws, row, 'C', f'=IFERROR({ix("date")},"")', DATE)
        auto(ws, row, 'D', f'=IFERROR(ABS(N({ix("inc")})-N({ix("out")})),0)', MONEY)
        auto(ws, row, 'E', f'=IFERROR({ix("acct")}&"／"&{ix("gl")},"")')
        helper(ws, row, 'G', f'=B{row}')
        row += 1
    ws.column_dimensions['G'].hidden = True
    c = ws.cell(d0, 5, f'=IF(COUNTIF({zj("ym")},{ym})>{N_VDIR},"这个月超过 {N_VDIR} 张，只列前 {N_VDIR} 张","")')
    c.font = F_WARN
    nm('L_凭证', f"OFFSET('{PZ}'!$G${d0 + 2},0,0,MAX(1,COUNTIF('{PZ}'!$G${d0 + 2}:$G${row - 1},\"?*\")),1)")
    ROWS['pz_dir'] = d0 + 2


def build_ledger(s, r):
    _yj(s[YJ], r)
    _fl(s[FL], r)
    _km(s[KM], r)
    _pz(s[PZ], r)
    _cf(s[CF], r)
