"""Formula pieces shared by the entry book and the report book."""
import re
from layout115 import N_MON


def looks_like_ref(name):
    """True when a defined name reads as a cell reference: A1 style (column A..XFD, row 1..1048576, e.g. msg1) or R1C1 style
    (R, C, R12, RC3…). WPS renames such names (msg1 → _msg1) when the book is opened or closed and every formula using them breaks;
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
    """position (1..) of the text in a fixed list, 0 when blank or not there"""
    aliases = aliases or {}
    out = '0'
    for n_, t in reversed(list(enumerate(items, 1))):
        names = [t] + aliases.get(n_, [])
        cond = 'OR(' + ','.join(f'{tr(ref)}="{x}"' for x in names) + ')' if len(names) > 1 else f'{tr(ref)}="{t}"'
        out = f'IF({cond},{n_},{out})'
    return out


def skey(x):
    """the key a code / number is compared with ("#" + trimmed text; numbers and text "123" are the same)"""
    return f'"#"&TRIM({x}&"")'


def gfloor(x):
    return f'MAX(0,{x})'


def km_of(x):
    """会计科目 position of a typed 科目 (code 1002 / 222106, "1002 银行存款" from the dropdown, or the name): 0 blank, −1 not there"""
    t = tr(x)
    lead = f'LEFT({t},FIND(" ",{t}&" ")-1)'
    code = f'IF(AND(ISNUMBER(--{lead}),OR(LEN({lead})=4,LEN({lead})=6)),--{lead}*IF(LEN({lead})=4,100,1),-1)'
    return f'IF({t}="",0,IFERROR(MATCH({code},科目代码用,0),IFERROR(MATCH({esc(t)},科目名称,0),-1)))'
