"""Formula pieces shared by the A104 entry book and report book."""


def esc(x):
    """lookup value with Excel wildcards switched off (names may contain * ? ~)"""
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def tr(x):
    return f'TRIM({x}&"")'


def key_of(x):
    """订单号 → lookup key: "#" & the text without spaces ("" when empty)"""
    return f'IF({tr(x)}="","","#"&SUBSTITUTE(SUBSTITUTE({tr(x)}," ",""),"　",""))'


def idx(x, name):
    """position of x in the named list (0 when blank or not there)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(tr(x))},{name},0),0))'


def pos(key, name):
    return f'IF({key}="",0,IFERROR(MATCH({esc(key)},{name},0),0))'


def rate_of(x):
    """税率 typed as 13% / 0.13 / 13 / "13%" → 0.13 ("" when empty or not a number)"""
    v = f'IF(ISNUMBER({x}),{x},IFERROR(VALUE(SUBSTITUTE({tr(x)},"%",""))/IF(ISNUMBER(FIND("%",{x}&"")),100,1),""))'
    return f'IF({tr(x)}="","",IF(ISNUMBER({v}),IF({v}>=1,{v}/100,{v}),""))'


def pct(x):
    return f'IF(ISNUMBER({x}),IF({x}>1,{x}/100,{x}),0)'


def ym_of(d):
    return f'(YEAR({d})*100+MONTH({d}))'
