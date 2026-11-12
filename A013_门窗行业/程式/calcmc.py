"""Formula pieces shared by the A013 门窗业 entry book and report book.

固定资产 depreciation (both books work it out the same way; month index mi(d) = YEAR(d)*12+MONTH(d)):
  base = ROUND(原值×(1−残值率), 2); D = ROUND(base ÷ 折旧月数, 2) a month;
  first month s0: assets on the books at the opening date (来源 期初、实物出资) = the opening month, later purchases = the month
  after 购置; 开账前已提 pu (typed, or D × the months from the month after 购置 to the month before 开账) comes off first;
  R = ⌈(base − pu) ÷ D⌉ months are left, the last one (last = s0 + R − 1) gets the remainder adj = base − pu − D·R (≤ 0);
  the 处置 month still counts, nothing after it (dm).
  cum_after(x) = depreciation taken after 开账 up to the end of month x."""


def esc(x):
    """lookup value with Excel wildcards switched off (names may contain * ? ~)"""
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def tr(x):
    return f'TRIM({x}&"")'


def idx(x, name):
    """position of x in the named list (0 when blank or not there)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(tr(x))},{name},0),0))'


def code_of(x, names):
    """position of the text x in a fixed list (1..n; 0 when blank or not one of them)"""
    t = tr(x)
    f = '0'
    for i, n in reversed(list(enumerate(names, 1))):
        f = f'IF({t}="{n}",{i},{f})'
    return f


def pct(x, default):
    """5% / 0.05 / 5 → 0.05 (default when not a number)"""
    return f'IF(ISNUMBER({x}),IF({x}>=1,{x}/100,{x}),{default})'


def mi(d):
    return f'(YEAR({d})*12+MONTH({d}))'


def dep_t(d):
    """the last month whose depreciation is taken by day d (a month counts at its last day)"""
    return f'(YEAR({d})*12+MONTH({d})-IF({d}<EOMONTH({d},0),1,0))'


def cum_after(x, D, s0, last, dm, R, adj):
    """depreciation taken after 开账 up to the end of month index x"""
    return (f'IF({R}>0,ROUND({D}*MAX(0,MIN({x},{last},{dm})-{s0}+1)+IF(AND({last}<={x},{last}<={dm}),{adj},0),2),0)')


def month_in(x):
    """月份 typed as a date (any day), a number like 202603, or text like 2026-03 / 2026年3月 / 2026/3 / 2026.3 → the first day of
    that month as a date serial ("" when blank, 0 when not readable)"""
    s = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(TRIM({x}&""),"年","-"),"月",""),"/","-"),".","-")'
    txt = f'IFERROR(DATEVALUE({s}&"-1"),IFERROR(DATEVALUE({s}),0))'
    num = f'IF(AND({x}>=190001,{x}<=299912),DATE(INT({x}/100),MOD({x},100),1),IF({x}>20000,DATE(YEAR({x}),MONTH({x}),1),0))'
    return f'IF({tr(x)}="","",IF(ISNUMBER({x}),{num},IF({txt}>0,DATE(YEAR({txt}),MONTH({txt}),1),0)))'


def ym(d):
    return f'(YEAR({d})*100+MONTH({d}))'
