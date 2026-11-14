"""Formula pieces shared by the A109 entry book and report book."""
from layout109 import N_MON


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


def mon(d, open_):
    """month number counted from the 开账 month (开账 month = 1)"""
    return f'((YEAR({d})-YEAR({open_}))*12+MONTH({d})-MONTH({open_})+1)'


def numok(*cells):
    """every cell empty or a number"""
    return 'AND(' + ','.join(f'OR({tr(c)}="",ISNUMBER({c}))' for c in cells) + ')'


def chooser(texts, x):
    return f'CHOOSE({x},{",".join(chr(34) + t + chr(34) for t in texts)})'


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
    """a date cell (time of day cut off), 20260105, or text like 2026-01-05 / 2026/01/05 / 2026-01-05 10:23:45 ("" when not a date)"""
    t = f'{ref}&""'
    return (f'IF(ISNUMBER({ref}),IF({ref}>=100000,IFERROR(DATE(LEFT({t},4),MID({t},5,2),MID({t},7,2)),""),IF({ref}<36526,"",INT({ref}))),'
            f'IFERROR(DATE(LEFT({t},4),MID({t},6,2),MID({t},9,2)),""))')


def dtv(ref):
    """like datev but keeps the time of day (text "2026-01-05 10:23:45" → date + time); "" when not a date"""
    t = f'{ref}&""'
    return (f'IF(ISNUMBER({ref}),IF({ref}>=100000,IFERROR(DATE(LEFT({t},4),MID({t},5,2),MID({t},7,2)),""),IF({ref}<36526,"",{ref})),'
            f'IFERROR(DATE(LEFT({t},4),MID({t},6,2),MID({t},9,2))+IFERROR(TIMEVALUE(TRIM(MID({t},12,8))),0),""))')


def skey(x):
    """the key a SKU code / alias is compared with ("#" + trimmed text; numbers and text "123" are the same)"""
    return f'"#"&TRIM({x}&"")'


def sku_of(code, name):
    """SKU position: code (or any alias) first, then the product name; 0 when neither fits"""
    k = esc(skey(code))
    byname = f'IF({tr(name)}="",0,IFERROR(MATCH({esc(tr(name))},商品名键,0),0))'
    return (f'IF({tr(code)}="",{byname},IFERROR(MATCH({k},商品键,0),IFERROR(MATCH({k},别名键1,0),IFERROR(MATCH({k},别名键2,0),'
            f'IFERROR(MATCH({k},别名键3,0),{byname})))))')


def sku_one(x):
    """SKU position from one cell that holds a code (or alias) or the product name"""
    return sku_of(x, x)


def rate_at(mi, cur, table='汇率_记账'):
    """记账汇率 of currency `cur` (position) in month `mi` (1 = 开账 month); CNY = 1; 0 when there is none"""
    return f'IF({cur}=1,1,IF(OR({cur}<1,{mi}<1,{mi}>{N_MON}),0,N(INDEX({table},{mi},{cur}))))'
