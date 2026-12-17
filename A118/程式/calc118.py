"""Formula pieces shared by the entry book and the report book."""
import re
from layout118 import N_MON


def looks_like_ref(name):
    """True when a defined name reads as a cell reference: A1 style (column A..XFD, row 1..1048576, e.g. msg1) or R1C1 style
    (R, C, R12, RC3…). WPS renames such names when the book is opened or closed and every formula using them breaks;
    Excel refuses them. LibreOffice accepts them, so the tests cannot see it: check every name when it is written (A089)."""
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
    """position of x in the named list (0 when blank or not there)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(tr(x))},{name},0),0))'


def idx_or_bad(x, name):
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


def code_of(ref, items, aliases=None):
    """position (1..) of the text in a fixed list, 0 when blank, −1 when not there"""
    aliases = aliases or {}
    out = '-1'
    for n_, t in reversed(list(enumerate(items, 1))):
        names = [t] + aliases.get(n_, [])
        cond = 'OR(' + ','.join(f'{tr(ref)}="{x}"' for x in names) + ')' if len(names) > 1 else f'{tr(ref)}="{t}"'
        out = f'IF({cond},{n_},{out})'
    return f'IF({tr(ref)}="",0,{out})'


def skey(x):
    """the key a plate / order number is compared with ("#" + trimmed text; numbers and text "123" are the same)"""
    return f'"#"&TRIM({x}&"")'


def q2(x):
    return f'ROUND({x},2)'


def clean(x):
    """text of a pasted number: thousands separators, currency signs and spaces taken out"""
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x}&"",",",""),"¥",""),"￥",""),"$","")'


def num(x):
    """exports keep numbers as text ("552.5", "1,234.50"): the number, 0 when empty or not a number"""
    return f'IF(ISNUMBER({x}),{x},IFERROR(--TRIM({clean(x)}),0))'


def isnumtxt(x):
    """empty, a number, or text that reads as a number"""
    return f'OR({tr(x)}="",ISNUMBER({x}),ISNUMBER(--TRIM({clean(x)})))'


def dtext(x):
    """the text of a pasted date cell made ready for dval(): 2026/11/26 0:00:00, 2026-11-26, 2026.11.26 → "2026/11/26 0:00:00 " (a space at
    the end; "" when the cell is a real date number)"""
    return f'IF(ISNUMBER({x}),"",SUBSTITUTE(SUBSTITUTE(TRIM({x}&""),"-","/"),".","/")&" ")'


def dval(x, s, with_time=False):
    """the date (with the time of day when with_time) of a pasted cell x whose dtext() is in s: a real date number, or text yyyy/m/d
    [h:mm:ss] with one- or two-digit month and day (the 汽修 export writes 2026/11/1 0:00:00); 0 when empty or not a date"""
    r1 = f'MID({s},6,99)'
    m = f'LEFT({r1},FIND("/",{r1})-1)'
    r2 = f'MID({r1},FIND("/",{r1})+1,99)'
    d = f'LEFT({r2},FIND(" ",{r2})-1)'
    val = f'DATE(LEFT({s},4),{m},{d})'
    if with_time:
        val += f'+IFERROR(TIMEVALUE(TRIM(MID({r2},FIND(" ",{r2})+1,99))),0)'
    num_ = x if with_time else f'INT({x})'
    return (f'IF(ISNUMBER({x}),IF(AND({x}>=36526,{x}<73051),{num_},0),IF({s}=" ",0,'
            f'IFERROR(IF(AND(--LEFT({s},4)>=2000,--LEFT({s},4)<=2100),{val},0),0)))')
