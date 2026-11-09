"""Formula pieces shared by the entry book and the report book of A102 A公司.

固定资产 depreciation (both books work it out the same way): month number mi(d) = YEAR(d)*12+MONTH(d); a month is depreciated
at its last day, so by day d the months up to dep_t(d) (= mi(d), or mi(d)−1 when d is not a month end) are done.
可提总额 = 原值 − ROUND(原值×残值率, 2); 月折旧额 md = ROUND(可提总额 ÷ (年限×12), 2); 次月起提 (first month b+1, b = 购置月);
开账前买的: 开账前已提 (typed, or md × the months from b+1 to the month before 开账); after 开账 the rest (rem) is taken from
f = MAX(b+1, 开账月) for nm = ⌈rem ÷ md⌉ months, the last month gets what is left; 当月处置当月照提, from the next month on no more:
E = MIN(f+nm−1, 处置月). acc(t) = depreciation taken after 开账 up to month t."""


def esc(x):
    """lookup value with Excel wildcards switched off (names may contain * ? ~)"""
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def tr(x):
    return f'TRIM({x}&"")'


def idx(x, name):
    """position of x in the named list (0 when blank or not there)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(tr(x))},{name},0),0))'


def arr(items):
    return '{' + ','.join(f'"{t}"' for t in items) + '}'


def pct(x):
    return f'IF(ISNUMBER({x}),IF({x}>1,{x}/100,{x}),0)'


def nonnum(x):
    """something typed that is not a number"""
    return f'AND({tr(x)}<>"",NOT(ISNUMBER({x})))'


def rate_of(x):
    """税率 typed as 13% / 0.13 / 13 / "13%" → 0.13 ("" when empty or not a number)"""
    v = f'IF(ISNUMBER({x}),{x},IFERROR(VALUE(SUBSTITUTE({tr(x)},"%",""))/IF(ISNUMBER(FIND("%",{x}&"")),100,1),""))'
    return f'IF({tr(x)}="","",IF(ISNUMBER({v}),IF({v}>=1,{v}/100,{v}),""))'


def mi(d):
    return f'(YEAR({d})*12+MONTH({d}))'


def dep_t(d):
    """the last month whose depreciation is taken by day d"""
    return f'(YEAR({d})*12+MONTH({d})-IF({d}<EOMONTH({d},0),1,0))'


def acc_after(t, md, f, nm, rem, E):
    """depreciation taken after 开账 up to month t"""
    cnt = f'MAX(0,MIN({t},{E})-{f}+1)'
    return f'IF({nm}=0,0,IF({cnt}>={nm},{rem},{md}*{cnt}))'
