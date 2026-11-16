"""Formula pieces shared by the A110 entry book and report book."""
from layout110 import N_MON, USES, USE_ALIAS, WEIGHT_UNITS


def esc(x):
    """lookup value with Excel wildcards switched off (names may contain * ? ~)"""
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def tr(x):
    return f'TRIM({x}&"")'


def idx(x, name):
    """position of x in the named list (0 when blank or not there)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(tr(x))},{name},0),0))'


def rate_of(x):
    """rate typed as 5% / 0.05 / 5 / "5%" → 0.05 ("" when empty or not a number)"""
    v = f'IF(ISNUMBER({x}),{x},IFERROR(VALUE(SUBSTITUTE({tr(x)},"%",""))/IF(ISNUMBER(FIND("%",{x}&"")),100,1),""))'
    return f'IF({tr(x)}="","",IF(ISNUMBER({v}),IF({v}>=1,{v}/100,{v}),""))'


def mon(d, open_='开账日'):
    """month number counted from the 开账 month (开账 month = 1)"""
    return f'((YEAR({d})-YEAR({open_}))*12+MONTH({d})-MONTH({open_})+1)'


def left(d):
    """days from d to the end of its month, d included (a pig that comes in on d is there that many days of the month)"""
    return f'(DAY(EOMONTH({d},0))-DAY({d})+1)'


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


def clean(x):
    """text of a pasted number: thousands separators, currency signs and spaces taken out"""
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x}&"",",",""),"¥",""),"￥","")'


def num(x):
    """exports keep numbers as text with thousands separators ("1,234.50"): the number, 0 when empty or not a number"""
    return f'IF(ISNUMBER({x}),{x},IFERROR(--TRIM({clean(x)}),0))'


def isnumtxt(x):
    """empty, a number, or text that reads as a number"""
    return f'OR({tr(x)}="",ISNUMBER({x}),ISNUMBER(--TRIM({clean(x)})))'


def datev(ref):
    """a date cell (time of day cut off), 20260105, or text like 2026-01-05 / 2026/01/05 / 2026-01-05 10:23:45 ("" when not a date)"""
    t = f'{ref}&""'
    return (f'IF(ISNUMBER({ref}),IF({ref}>=100000,IFERROR(DATE(LEFT({t},4),MID({t},5,2),MID({t},7,2)),""),IF({ref}<36526,"",INT({ref}))),'
            f'IFERROR(DATE(LEFT({t},4),MID({t},6,2),MID({t},9,2)),""))')


def skey(x):
    """the key a code / number is compared with ("#" + trimmed text; numbers and text "123" are the same)"""
    return f'"#"&TRIM({x}&"")'


def item_of(code, name):
    """物料 position: the code first, then the name; 0 when neither fits"""
    k = esc(skey(code))
    byname = f'IF({tr(name)}="",0,IFERROR(MATCH({esc(tr(name))},物料名键,0),0))'
    return f'IF({tr(code)}="",{byname},IFERROR(MATCH({k},物料编码键,0),{byname}))'


def item_one(x):
    """物料 position from one cell that holds a code or the name"""
    return item_of(x, x)


def batch_of(x):
    """批次 position of a batch number (0 when blank or not there)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(skey(x))},批次键,0),0))'


def sow_of(x):
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(skey(x))},种猪键,0),0))'


def use_code(x):
    """用在: 1 种猪群 … 5 销售费用, 6 a batch number, −1 not known, 0 blank"""
    fixed = code_of(x, USES, USE_ALIAS)
    return f'IF({tr(x)}="",0,IF({fixed}>0,{fixed},IF({batch_of(x)}>0,6,-1)))'


def wfac(u):
    """公斤 per unit for weight units (公斤 1, 斤 0.5, 吨 1000 …); 0 for other units"""
    out = '0'
    for name, f in reversed(list(WEIGHT_UNITS.items())):
        out = f'IF(EXACT({tr(u)},"{name}"),{f},{out})'
    return out
