"""Formula pieces shared by the 泓溢鞋业 entry book and report book."""


def esc(x):
    """lookup value with Excel wildcards switched off (names may contain * ? ~)"""
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def tr(x):
    return f'TRIM({x}&"")'


def key_of(x):
    """合同号／单号／柜号 → lookup key: "#" & the text without spaces ("" when empty). The "#" keeps an 18-digit 报关单号 or a
    long number from being compared as a number (Excel and WPS compare number-like text with 15 significant digits)."""
    return f'IF({tr(x)}="","","#"&SUBSTITUTE(SUBSTITUTE({tr(x)}," ",""),"　",""))'


def idx(x, name):
    """position of x in the named list (0 when blank or not there)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(tr(x))},{name},0),0))'


def pos(key, name):
    return f'IF({key}="",0,IFERROR(MATCH({esc(key)},{name},0),0))'


def rate_of(x):
    """税率 typed as 13% / 0.13 / 13 / "13%" → 0.13 ("" when empty or not a number)"""
    v = f'IF(ISNUMBER({x}),{x},IFERROR(VALUE(SUBSTITUTE({tr(x)},"%",""))/IF(ISNUMBER(FIND("%",{x}&"")),100,1),""))'
    return f'IF({tr(x)}="","",IF(ISNUMBER({v}),IF({v}>=1,{v}/100,{v}),""))'


def pct(x, default):
    """13% / 0.13 / 13 → 0.13 (default when not a number)"""
    return f'IF(ISNUMBER({x}),IF({x}>=1,{x}/100,{x}),{default})'


def ym_of(d):
    return f'(YEAR({d})*100+MONTH({d}))'


def code_of(x, names):
    """position of the text x in a fixed list (1..n; 0 when blank or not one of them)"""
    t = tr(x)
    f = '0'
    for i, n in reversed(list(enumerate(names, 1))):
        f = f'IF({t}="{n}",{i},{f})'
    return f


def month_in(x):
    """所属月份 / 月份 typed as a date (any day), a number like 202603, or text like 2026-03 / 2026年3月 / 2026/3 → the first day
    of that month as a date serial ("" when blank, 0 when not readable)"""
    s = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(TRIM({x}&""),"年","-"),"月",""),"/","-"),".","-")'
    txt = f'IFERROR(DATEVALUE({s}&"-1"),IFERROR(DATEVALUE({s}),0))'
    num = f'IF(AND({x}>=190001,{x}<=299912),DATE(INT({x}/100),MOD({x},100),1),IF({x}>20000,DATE(YEAR({x}),MONTH({x}),1),0))'
    return f'IF({tr(x)}="","",IF(ISNUMBER({x}),{num},IF({txt}>0,DATE(YEAR({txt}),MONTH({txt}),1),0)))'


def batch_code(x):
    """付款批次 typed as 2026-05上 / 2026-5下 / 2026年5月上 → yyyymm*10 + 1 (上：1～15 日) or 2 (下：16 日～月底); 0 when blank, -1 when
    not readable"""
    t = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(TRIM({x}&""),"年","-"),"月",""),"/","-"),"半","")'
    h = f'IF(RIGHT({t},1)="上",1,IF(RIGHT({t},1)="下",2,0))'
    y = f'IFERROR(VALUE(LEFT({t},4)),0)'
    m = f'IFERROR(VALUE(MID({t},6,LEN({t})-6)),0)'
    return (f'IF({tr(x)}="",0,IF(AND({h}>0,{y}>=2000,{y}<=2100,{m}>=1,{m}<=12,MID({t},5,1)="-"),'
            f'({y}*100+{m})*10+{h},-1))')


def batch_of_date(d):
    """装柜日期 → yyyymm*10 + 1 (1～15 日) / 2 (16 日～月底)"""
    return f'(({ym_of(d)})*10+IF(DAY({d})<=15,1,2))'


def batch_text(code):
    """yyyymm*10+h → "2026-05上" """
    return f'IF({code}<=0,"",INT({code}/1000)&"-"&TEXT(MOD(INT({code}/10),100),"00")&IF(MOD({code},10)=1,"上","下"))'


def batch_due(code):
    """the payment rule: 1～15 日装柜 → 次月月底；16 日～月底 → 次次月 15 日"""
    y, m = f'INT({code}/1000)', f'MOD(INT({code}/10),100)'
    return f'IF({code}<=0,0,IF(MOD({code},10)=1,DATE({y},{m}+2,0),DATE({y},{m}+2,15)))'


def num(x):
    return f'IF(ISNUMBER({x}),{x},IFERROR(VALUE(SUBSTITUTE(SUBSTITUTE({x}&"",",",""),"¥","")),0))'
