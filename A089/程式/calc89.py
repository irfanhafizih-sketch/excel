"""Formula pieces of the A089 report book."""


def esc(x):
    """lookup value with Excel wildcards switched off (names may contain * ? ~)"""
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def tr(x):
    return f'TRIM({x}&"")'


def idx(x, name):
    """position of the (already trimmed) text x in the local list `name` (0 when blank or not there)"""
    return f'IF({x}="",0,IFERROR(MATCH({esc(x)},{name},0),0))'


def code_of(x, names):
    """position of the text x in a fixed list (1..n; 0 when not one of them; x already trimmed)"""
    f = '0'
    for i, n in reversed(list(enumerate(names, 1))):
        f = f'IF({x}="{n}",{i},{f})'
    return f


def pct(x, default='0'):
    """5% / 0.05 / 5 → 0.05 (default when blank / not a number)"""
    return f'IF(ISNUMBER({x}),IF({x}>=1,{x}/100,{x}),{default})'


def mi(d):
    return f'(YEAR({d})*12+MONTH({d}))'


def ym(d):
    return f'(YEAR({d})*100+MONTH({d}))'


def month_in(x):
    """月份 typed as a date, a number like 202603, or text like 2026-03 / 2026年3月 / 2026/3 / 2026.3 → the first day of that month
    (0 when blank or not readable)"""
    s = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(TRIM({x}&""),"年","-"),"月",""),"/","-"),".","-")'
    txt = f'IFERROR(DATEVALUE({s}&"-1"),IFERROR(DATEVALUE({s}),0))'
    num = f'IF(AND({x}>=190001,{x}<=299912),DATE(INT({x}/100),MOD({x},100),1),IF({x}>20000,DATE(YEAR({x}),MONTH({x}),1),0))'
    return f'IF({tr(x)}="",0,IF(ISNUMBER({x}),{num},IF({txt}>0,DATE(YEAR({txt}),MONTH({txt}),1),0)))'


def num_or_blank(ref):
    """a raw entry cell → its value, or "" when the cell is empty (so 0 typed and nothing typed are told apart)"""
    return f'=IF({ref}&""="","",{ref})'
