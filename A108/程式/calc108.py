"""Formula pieces shared by the A108 entry book and report book."""


def esc(x):
    """lookup value with Excel wildcards switched off (names, models may contain * ? ~)"""
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def tr(x):
    return f'TRIM({x}&"")'


def idx(x, name):
    """position of x in the named list (0 when blank or not there)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(tr(x))},{name},0),0))'


def mkey(x):
    """型号 → lookup key: "#" & the trimmed text (so 980 typed as a number and "980" typed as text are the same model, and a long
    part number is never read as a number)"""
    return f'IF({tr(x)}="","","#"&{tr(x)})'


def midx(x, name):
    """position of the 型号 in x in the named list of model keys (0 when blank or not there)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(mkey(x))},{name},0),0))'


def pct(x):
    """13% / 0.13 / 13 → 0.13 (0 when not a number)"""
    return f'IF(ISNUMBER({x}),IF({x}>1,{x}/100,{x}),0)'


def rate_of(x):
    """税率 typed as 13% / 0.13 / 13 / "13%" → 0.13 ("" when empty or not a number)"""
    v = f'IF(ISNUMBER({x}),{x},IFERROR(VALUE(SUBSTITUTE({tr(x)},"%",""))/IF(ISNUMBER(FIND("%",{x}&"")),100,1),""))'
    return f'IF({tr(x)}="","",IF(ISNUMBER({v}),IF({v}>=1,{v}/100,{v}),""))'


def num(x):
    return f'IF(ISNUMBER({x}),{x},IFERROR(VALUE(SUBSTITUTE(SUBSTITUTE({x}&"",",",""),"¥","")),0))'


def datev(x):
    s = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(TRIM({x}&""),"年","-"),"月","-"),"日",""),"/","-")'
    return f'IF(ISNUMBER({x}),INT({x}),IFERROR(DATEVALUE(IFERROR(LEFT({s},FIND(" ",{s})-1),{s})),""))'


def code_of(x, names):
    """position of the text x in a fixed list (1..n; 0 when blank or not one of them)"""
    t = tr(x)
    f = '0'
    for i, n in reversed(list(enumerate(names, 1))):
        f = f'IF({t}="{n}",{i},{f})'
    return f
