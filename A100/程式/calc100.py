"""Formula pieces shared by the entry book (contract sheets, as of 基础资料「截止日期」) and the report book (合同底稿, as of the
首页 dates), so both work a contract out the same way.

销售安装 / 采购 contracts are paid by five milestones: 预付 (on the signing date), 排产 (排产日期), 到货 (到货日期), 验收 (验收日期)
and 质保金 (质保到期日 = 验收日期 + 质保期). The amounts: 预付 / 排产 / 到货 = 合同金额×比例, 质保金 = 结算金额×质保金%, 验收 = 结算金额 −
the other four (so the five always add up to the 结算金额). A milestone is "billed" (应收 / 应付) once its date has come.
利润表: a 销售安装 project (contracts with the same 项目名称) is recognised on its 项目确认日 pc (the latest 收入确认日期 of its contracts,
0 while one of them has none): every milestone counts on MAX(its date, pc); purchase contracts bought for the project the same way.

维保 contracts bill every k months (月付 1, 季付 3, 半年付 6, 年付 12) from the 起始日期 to the 终止日期 (or the 提前终止日期):
period i covers EDATE(起始, i·k) .. EDATE(起始, (i+1)·k) − 1, the last one stops at the end date. 期初 = billed on the first day of
the period, 期末 = on its last day. 合同月数 M = whole months from 起始 to 终止 + 1 day (a part month counts as a month), periods
N = ⌈M / k⌉, billed by day d = 月费 × MIN(n(d)·k, M) where n(d) = the number of periods billed by day d.
cnt(y) = how many i ≥ 1 have EDATE(起始, i·k) ≤ y (month arithmetic, then one EDATE check for month ends)."""


def esc(x):
    """lookup value with Excel wildcards switched off (names may contain * ? ~)"""
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def tr(x):
    return f'TRIM({x}&"")'


def key_of(x):
    """合同号 / 单号 → lookup key: "#" & the text without spaces ("" when empty)"""
    return f'IF({tr(x)}="","","#"&SUBSTITUTE(SUBSTITUTE({tr(x)}," ",""),"　",""))'


def idx(x, name):
    """position of x in the named list (0 when blank or not there)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(tr(x))},{name},0),0))'


def mod_index(x):
    return f'IF({tr(x)}="销售安装",1,IF({tr(x)}="维修保养",2,IF({tr(x)}="配件",3,IF({tr(x)}="公共",4,0))))'


def mod_name(i):
    return f'IF({i}=0,"",CHOOSE({i},"销售安装","维修保养","配件","公共"))'


def rate_of(x):
    """税率 typed as 13% / 0.13 / 13 / "13%" → 0.13 ("" when empty or not a number)"""
    v = f'IF(ISNUMBER({x}),{x},IFERROR(VALUE(SUBSTITUTE({tr(x)},"%",""))/IF(ISNUMBER(FIND("%",{x}&"")),100,1),""))'
    return f'IF({tr(x)}="","",IF(ISNUMBER({v}),IF({v}>=1,{v}/100,{v}),""))'


# ---------------------------------------------------------------- milestone contracts
def ms_own(a, d, x, d0):
    """billed by day x: a / d = dicts {1..4: cell} of the milestone amounts and dates (date 0 = not reached); milestones before
    d0 (开账日) are already in the opening balances and do not count"""
    return '+'.join(f'IF(AND({d[j]}>={d0},{d[j]}<={x}),{a[j]},0)' for j in sorted(a))


def ms_gross(a, d, x):
    """all the milestones whose date has come by day x (also the ones before 开账)"""
    return '+'.join(f'IF(AND({d[j]}>0,{d[j]}<={x}),{a[j]},0)' for j in sorted(a))


def ms_rec(a, r, x, d0):
    """milestones recognised (利润表) by day x: r = their recognition dates (0 = not yet), from 开账 d0 on"""
    return '+'.join(f'IF(AND({r[j]}>={d0},{r[j]}<={x}),{a[j]},0)' for j in sorted(a))


# ---------------------------------------------------------------- 维保 contracts
def wb_months(S, E, sym, sd):
    """合同月数: whole months from S to E+1, plus one for a part month"""
    m0 = f'(YEAR({E}+1)*12+MONTH({E}+1)-{sym}-IF(DAY({E}+1)<{sd},1,0))'
    return f'{m0}+IF(EDATE({S},{m0})<{E}+1,1,0)'


def wb_cnt(S, k, sym, sd, y):
    """how many i ≥ 1 have EDATE(S, i·k) ≤ y (y ≥ S)"""
    q = f'INT((YEAR({y})*12+MONTH({y})-{sym}-IF(DAY({y})<{sd},1,0))/{k})'
    return f'{q}+IF(EDATE({S},({q}+1)*{k})<={y},1,0)'


def wb_y(d, tmu):
    """the day cnt() is taken at: 期初 → d, 期末 → d+1"""
    return f'({d}+1-{tmu})'


def wb_n(c, d, S, E, N, tmu):
    """periods billed by day d, given c = cnt(wb_y(d))"""
    return f'IF(OR({N}<=0,{d}<{S}),0,IF({tmu}=1,MIN({N},{c}+1),MIN({N}-1,{c})+IF({d}>={E},1,0)))'


def wb_amt(fee, n, k, M):
    return f'ROUND({fee}*MIN({n}*{k},{M}),2)'


# ---------------------------------------------------------------- 维保 revenue, month by month
def wb_rec(fee, S, E, M, sym, sd, x):
    """维保 revenue recognised by day x (gross, also before 开账): one 月费 when each contract month ends (EDATE(S,i)−1, the
    last one on E): n = MIN(M−1, cnt₁(x+1)) + (x ≥ E), the 期末 count with k = 1"""
    c = wb_cnt(S, 1, sym, sd, f'({x}+1)')
    return f'IF(OR({S}=0,{x}<{S}),0,ROUND({fee}*MIN(MIN({M}-1,{c})+IF({x}>={E},1,0),{M}),2))'


def wb_rec_me(fee, S, E, M, sym, sd, x):
    """the same for a month end x (x+1 is the first day of a month): cnt₁(x+1) = months(x+1) − sym − (sd > 1)"""
    c = f'MAX(0,YEAR({x}+1)*12+MONTH({x}+1)-{sym}-IF({sd}>1,1,0))'
    return f'IF(OR({S}=0,{x}<{S}),0,ROUND({fee}*MIN(MIN({M}-1,{c})+IF({x}>={E},1,0),{M}),2))'
