"""Formula pieces shared by the entry book and the report book."""
import re
from layout_wd import N_MON


def looks_like_ref(name):
    """True when a defined name reads as a cell reference: A1 style (column A..XFD, row 1..1048576) or R1C1 style. WPS renames such
    names when the book is opened and every formula using them breaks; Excel refuses them (A089)."""
    m = re.fullmatch(r'([A-Za-z]{1,3})([0-9]+)', name)
    if m:
        c = 0
        for ch in m.group(1).upper():
            c = c * 26 + ord(ch) - 64
        if c <= 16384 and 1 <= int(m.group(2)) <= 1048576:
            return True
    return bool(re.fullmatch(r'[RrCc]|[Rr][0-9]*[Cc]?[0-9]*', name))


def check_name(name):
    assert not looks_like_ref(name), ('defined name reads as a cell reference (WPS renames it, Excel refuses it)', name)
    return name


def esc(x):
    """lookup value with Excel wildcards switched off (names may contain * ? ~)"""
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def tr(x):
    return f'TRIM({x}&"")'


def idx(x, name):
    """position of x in the named list (0 when blank, −1 when not there)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(tr(x))},{name},0),-1))'


def rate_of(x):
    """rate typed as 5% / 0.05 / 5 / "5%" → 0.05; "" when empty or not a number"""
    v = f'IF(ISNUMBER({x}),{x},IFERROR(VALUE(SUBSTITUTE({tr(x)},"%",""))/IF(ISNUMBER(FIND("%",{x}&"")),100,1),""))'
    return f'IF({tr(x)}="","",IF(ISNUMBER({v}),IF({v}>=1,{v}/100,{v}),""))'


def mon(d, open_='开账日'):
    """month number counted from the 开账 month (开账 month = 1)"""
    return f'((YEAR({d})-YEAR({open_}))*12+MONTH({d})-MONTH({open_})+1)'


def numok(*cells):
    """every cell empty or a number"""
    return 'AND(' + ','.join(f'OR({tr(c)}="",ISNUMBER({c}))' for c in cells) + ')'


def chooser(texts, x):
    return f'CHOOSE({x},{",".join(chr(34) + t + chr(34) for t in texts)})'


def code_of(ref, items):
    """position (1..) of the text in a fixed list, 0 when blank, −1 when not one of them"""
    out = '-1'
    for n_, t in reversed(list(enumerate(items, 1))):
        out = f'IF({tr(ref)}="{t}",{n_},{out})'
    return f'IF({tr(ref)}="",0,{out})'


def skey(x):
    """the key a code / number is compared with ("#" + trimmed text; numbers and text "123" are the same)"""
    return f'"#"&TRIM({x}&"")'


def clean(x):
    """text of a pasted number: thousands separators, currency signs and spaces taken out"""
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x}&"",",",""),"¥",""),"￥",""),"$","")'


def num(x):
    """exports keep numbers as text with thousands separators ("1,234.50"): the number, 0 when empty or not a number"""
    return f'IF(ISNUMBER({x}),{x},IFERROR(--TRIM({clean(x)}),0))'


def isnumtxt(x):
    """empty, a number, or text that reads as a number"""
    return f'OR({tr(x)}="",ISNUMBER({x}),ISNUMBER(--TRIM({clean(x)})))'


def datev(ref):
    """a date cell (time of day cut off), 20260105, or text like 2026-01-05 / 2026/01/05 / 2026-01-05 10:23:45 (0 when not a date)"""
    t = f'{ref}&""'
    return (f'IF(ISNUMBER({ref}),IF({ref}>=100000,IFERROR(DATE(LEFT({t},4),MID({t},5,2),MID({t},7,2)),0),IF({ref}<36526,0,INT({ref}))),'
            f'IFERROR(DATE(LEFT({t},4),MID({t},6,2),MID({t},9,2)),0))')


def dval(d):
    """the date of a typed cell (0 when not a date)"""
    return f'IF(ISNUMBER({d}),IF({d}>=36526,INT({d}),0),0)'


def wild(x):
    return f'OR(ISNUMBER(FIND("*",{x})),ISNUMBER(FIND("?",{x})),ISNUMBER(FIND("~",{x})))'


def div(a, b):
    return f'IF(ABS({b})<0.000001,0,({a})/({b}))'
