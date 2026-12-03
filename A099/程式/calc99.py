"""Formula pieces shared by the A099 entry book and report book."""
import re
from layout99 import N_MON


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
    """exports keep numbers as text with thousands separators ("1,234.50", "¥500.00"): the number, 0 when empty or not a number"""
    return f'IF(ISNUMBER({x}),{x},IFERROR(--TRIM({clean(x)}),0))'


def isnumtxt(x):
    """empty, a number, or text that reads as a number"""
    return f'OR({tr(x)}="",ISNUMBER({x}),ISNUMBER(--TRIM({clean(x)})))'


def _txt_date(t):
    """text 2026-01-05 / 2026/01/05 (time after a space is fine); 2026/1/5 through DATEVALUE"""
    return (f'IFERROR(DATE(LEFT({t},4),MID({t},6,2),MID({t},9,2)),'
            f'IFERROR(DATEVALUE(LEFT({t},FIND(" ",{t}&" ")-1)),""))')


def datev(ref):
    """a date cell (time of day cut off), 20260105, or text like 2026-01-05 / 2026/01/05 / 2026-01-05 10:23:45 ("" when not a date)"""
    t = f'TRIM({ref}&"")'
    return (f'IF(ISNUMBER({ref}),IF({ref}>=100000,IFERROR(DATE(LEFT({t},4),MID({t},5,2),MID({t},7,2)),""),IF({ref}<36526,"",INT({ref}))),'
            f'{_txt_date(t)})')


def dtv(ref):
    """like datev but keeps the time of day (text "2026-01-05 10:23:45" → date + time); "" when not a date"""
    t = f'TRIM({ref}&"")'
    d = _txt_date(t)
    return (f'IF(ISNUMBER({ref}),IF({ref}>=100000,IFERROR(DATE(LEFT({t},4),MID({t},5,2),MID({t},7,2)),""),IF({ref}<36526,"",{ref})),'
            f'IF(ISNUMBER({d}),{d}+IFERROR(TIMEVALUE(TRIM(MID({t},FIND(" ",{t}&" ")+1,8))),0),""))')


def okey(x):
    """order-number key: "#" + the text with ' ` and spaces taken out ("" when empty); exports put ' or ` in front of long numbers,
    and Excel's COUNTIF/SUMIFS would read a bare 19-digit text as a number (only 15 digits count), so the key starts with #"""
    t = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(TRIM({x}&""),"\'",""),"`","")," ",""),CHAR(9),"")'
    return f'IF({t}="","","#"&{t})'


def py_okey(v):
    """the same key in Python (for the models and migration)"""
    if v is None:
        return ''
    if isinstance(v, float) and v == int(v):
        v = int(v)
    s = str(v).strip().replace("'", '').replace('`', '').replace(' ', '').replace('\t', '')
    return '#' + s if s else ''


def py_num(v):
    if v is None or v == '':
        return 0.0
    if isinstance(v, bool):
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).replace(',', '').replace('¥', '').replace('￥', '').replace('$', '').strip()
    try:
        return float(s)
    except ValueError:
        return 0.0


def py_isnum(v):
    if v is None or str(v).strip() == '':
        return True
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return True
    s = str(v).replace(',', '').replace('¥', '').replace('￥', '').replace('$', '').strip()
    try:
        float(s)
        return True
    except ValueError:
        return False


def month_ok(mi):
    return f'AND({mi}>=1,{mi}<={N_MON})'


def check_name(n):
    """defined names that look like a cell (ABC12, R1C1) are renamed by WPS and break every formula (A089)"""
    assert not re.fullmatch(r'[A-Za-z]{1,3}\d+', n), n
    assert not re.fullmatch(r'[Rr]\d*[Cc]\d*', n), n
    assert not re.fullmatch(r'[RrCc]', n), n
    return n
