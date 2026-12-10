"""Formula pieces shared by the entry book and the report book."""
import re
from layout116 import N_MON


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


def noi_pre(no):
    """资金台帐的单号 → 1 礼品卡订单（starts with 订单前缀）, 2 超市卡批次（批次前缀）, 0 blank, −1 neither. There the 单号 only picks the
    版块, so it reads the two prefixes instead of the order and batch lists: a lookup of 订单键／批次键 made every new order or batch
    re-calculate the 6,000 rows of 资金台帐 (LibreOffice 2.9 s → 1.4 s). The other tables find the order / batch itself (采购登记,
    超市卡兑换, 往来调整, 发票) and keep the lookup."""
    t = tr(no)
    return (f'IF({t}="",0,IF(AND(订单前缀<>"",LEFT({t},LEN(订单前缀))=订单前缀),1,'
            f'IF(AND(批次前缀<>"",LEFT({t},LEN(批次前缀))=批次前缀),2,-1)))')


def skey(x):
    """the key a code / number is compared with ("#" + trimmed text; numbers and text "123" are the same)"""
    return f'"#"&TRIM({x}&"")'


def gfloor(x):
    return f'MAX(0,{x})'


def num(x):
    """a number typed as text (1,234.50 / ¥1234) → the number (0 when not a number)"""
    return f'IF(ISNUMBER({x}),{x},IFERROR(VALUE(SUBSTITUTE(SUBSTITUTE({x}&"",",",""),"¥","")),0))'


def datev(x):
    """a date, or a date typed as text (2026-10-31 / 2026/10/31 / 2026年10月31日, a time after it is fine) → the date ("" when not one)"""
    s = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(TRIM({x}&""),"年","-"),"月","-"),"日",""),"/","-")'
    return f'IF(ISNUMBER({x}),INT({x}),IFERROR(DATEVALUE(IFERROR(LEFT({s},FIND(" ",{s})-1),{s})),""))'


def seg_code(x, allow_pub=True):
    """版块 text → 1 / 2 / 3 (公共); 0 when blank, −1 when not one of them (版块1名, 版块2名 are the names the settings give)"""
    pub = f',IF({tr(x)}="公共",3,-1)' if allow_pub else ',-1'
    return f'IF({tr(x)}="",0,IF({tr(x)}=版块1名,1,IF({tr(x)}=版块2名,2{pub})))'


def rng_key(lo):
    """SUMIFS criteria pair on a key column: lo ≤ key < lo + 1000 (all months of one unit / version)"""
    return f'">="&({lo}),"<"&({lo})+1000'
