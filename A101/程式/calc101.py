"""Formula pieces shared by the A101 entry book and report book."""


def esc(x):
    """lookup value with Excel wildcards switched off (names may contain * ? ~)"""
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def tr(x):
    return f'TRIM({x}&"")'


def idx(x, name):
    """position of x in the named list (0 when blank or not there)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(tr(x))},{name},0),0))'


def kgw(u):
    """公斤 in one unit u (斤 0.5, 公斤/千克 1, 吨 1000; 0 = not a weight unit)"""
    t = tr(u)
    return f'IF({t}="斤",0.5,IF(OR({t}="公斤",{t}="千克",{t}="kg",{t}="KG"),1,IF({t}="吨",1000,0)))'


def pct(x):
    """13% / 0.13 / 13 → 0.13 (0 when not a number)"""
    return f'IF(ISNUMBER({x}),IF({x}>1,{x}/100,{x}),0)'


def rate_of(x):
    """税率 typed as 9% / 0.09 / 9 / "9%" → 0.09 ("" when empty or not a number)"""
    v = f'IF(ISNUMBER({x}),{x},IFERROR(VALUE(SUBSTITUTE({tr(x)},"%",""))/IF(ISNUMBER(FIND("%",{x}&"")),100,1),""))'
    return f'IF({tr(x)}="","",IF(ISNUMBER({v}),IF({v}>=1,{v}/100,{v}),""))'


def num(x):
    return f'IF(ISNUMBER({x}),{x},IFERROR(VALUE(SUBSTITUTE(SUBSTITUTE({x}&"",",",""),"¥","")),0))'


def datev(x):
    s = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(TRIM({x}&""),"年","-"),"月","-"),"日",""),"/","-")'
    return f'IF(ISNUMBER({x}),INT({x}),IFERROR(DATEVALUE(IFERROR(LEFT({s},FIND(" ",{s})-1),{s})),""))'


def mi(x):
    """month number of the last month end on or before day x (YEAR*12+MONTH, one less when x is not a month end)"""
    return f'(YEAR({x})*12+MONTH({x})-IF({x}<EOMONTH({x},0),1,0))'


def accd(x, ok, cap, p0, mdep, mD, bm):
    """固定资产 depreciation accrued up to day x (not taken out at disposal): straight line from the month after 购入 (or the 开账
    month for assets bought before 开账, on top of 开账前已提), no depreciation from the 处置 month on, never more than cap"""
    return f'IF({ok}=0,0,MIN({cap},{p0}+{mdep}*MAX(0,MIN({mi(x)},{mD}-1)-{bm})))'
