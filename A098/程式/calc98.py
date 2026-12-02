"""Formula pieces shared by the entry book and the report book (A098)."""
import re
from layout98 import D_MIN, D_MAX


def looks_like_ref(name):
    """True when a defined name reads as a cell reference: A1 style (column A..XFD, row 1..1048576, e.g. msg1) or R1C1 style
    (R, C, R12, RC3…). WPS renames such names when the book is opened or closed and every formula using them breaks (A089)."""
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


def numok(*cells):
    """every cell empty or a number"""
    return 'AND(' + ','.join(f'OR({tr(c)}="",ISNUMBER({c}))' for c in cells) + ')'


def rate_of(x):
    """rate typed as 7% / 0.07 / 7 / "7%" → 0.07; "" when empty or not a number"""
    v = f'IF(ISNUMBER({x}),{x},IFERROR(VALUE(SUBSTITUTE({tr(x)},"%",""))/IF(ISNUMBER(FIND("%",{x}&"")),100,1),""))'
    return f'IF({tr(x)}="","",IF(ISNUMBER({v}),IF({v}>=1,{v}/100,{v}),""))'


def dateval(x):
    """日期 → serial (0 when blank or not a date): a real date, or text like 2026-10-08 / 2026/10/8 / 2026.10.8 (time after it is ok);
    outside 2000-01-01 … 2100-12-31 counts as wrong (10.2 typed as a number is not a date)"""
    t = f'TRIM(LEFT({tr(x)},10))'
    v = f'IF(ISNUMBER({x}),INT({x}),IFERROR(INT(DATEVALUE(SUBSTITUTE(SUBSTITUTE({t},".","-"),"/","-"))),0))'
    return f'IF({tr(x)}="",0,IF(AND({v}>={D_MIN},{v}<={D_MAX}),{v},0))'


def cn_int(n):
    """人民币大写 of the integer n (1 ≤ n < 1E12), without TEXT(…,"[DBNum2][$-804]0") (WPS and Excel write that one digit at a time;
    only LibreOffice adds the units): every digit gets its unit (a zero is a space and loses its unit), TRIM merges the spaces, a space
    left before 亿／万 goes, the other spaces become 零 (10100 → 壹万零壹佰, 103600 → 壹拾万叁仟陆佰). Same as 酒源锦程物流 reportwl."""
    T = '" 壹贰叁肆伍陆柒捌玖"'
    dig = lambda k: f'MID({T},INT(MOD({n},{10 ** (13 - k)})/{10 ** (12 - k)})+1,1)'
    unit = {1: '"仟"', 2: '"佰"', 3: '"拾"', 4: f'IF({n}>=100000000,"亿","")', 5: '"仟"', 6: '"佰"', 7: '"拾"',
            8: f'IF(MOD(INT({n}/10000),10000)>0,"万","")', 9: '"仟"', 10: '"佰"', 11: '"拾"'}
    raw = '&'.join(dig(k) + ('&' + unit[k] if k in unit else '') for k in range(1, 13))
    s1 = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({raw}," 仟"," ")," 佰"," ")," 拾"," ")'
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(TRIM({s1})," 亿","亿")," 万","万")," ","零")'


def cn_upper(x):
    """人民币大写 of x: 捌万肆仟壹佰玖拾玖元伍角整 (负数前面加「负」)"""
    c = f'ROUND(ABS({x})*100,0)'
    yuan, jiao, fen = f'INT({c}/100)', f'INT(MOD({c},100)/10)', f'MOD({c},10)'
    D = lambda v: f'MID("零壹贰叁肆伍陆柒捌玖",{v}+1,1)'
    return (f'IF({c}=0,"零元整",IF({x}<0,"负","")&IF({yuan}>0,{cn_int(yuan)}&"元","")&IF(MOD({c},100)=0,"整",'
            f'IF({jiao}>0,{D(jiao)}&"角",IF({yuan}>0,"零",""))&IF({fen}>0,{D(fen)}&"分","整")))')


def pct(x):
    """13% / 0.13 / 13 → 0.13 (0 when not a number)"""
    return f'IF(ISNUMBER({x}),IF({x}>1,{x}/100,{x}),0)'


def mi(x):
    """month number of the last month end on or before day x (YEAR*12+MONTH, one less when x is not a month end)"""
    return f'(YEAR({x})*12+MONTH({x})-IF({x}<EOMONTH({x},0),1,0))'


def accd(x, ok, cap, p0, mdep, mD, bm):
    """固定资产 depreciation accrued up to day x: straight line from the month after 购入 (or the 开账 month for assets bought before
    开账, on top of 开账前已提), none from the 处置 month on, never more than cap (A101)"""
    return f'IF({ok}=0,0,MIN({cap},{p0}+{mdep}*MAX(0,MIN({mi(x)},{mD}-1)-{bm})))'
