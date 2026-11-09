"""Formula pieces shared by the A105 entry book and report book.

Fee lookup (费率表): every valid 费率表 row gets a numeric code = (((合同序×1000 + 槽)×100 + 区域序)×100000) + 生效日, where 槽 = 产品序
(0 = all products of the contract) for 按数量 / 按金额比例, 300 + 产品序 for 固定月费 and 900 + 活动类型序 for 按活动; 区域序 0 = all
regions. A 流向 row of contract c, product p, region r on day d takes the code with the biggest 生效日 ≤ d among (p, r), then (p, 0),
(0, r), (0, 0): MAXIFS(code, code, ">="&prefix, code, "<="&prefix+d) for each prefix, the first one found wins."""


def esc(x):
    """lookup value with Excel wildcards switched off (names may contain * ? ~)"""
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def tr(x):
    return f'TRIM({x}&"")'


def key_of(x):
    """合同号 / 单号 → lookup key: "#" & the text without spaces ("" when empty)"""
    return f'IF({tr(x)}="","","#"&SUBSTITUTE(SUBSTITUTE({tr(x)}," ",""),"　",""))'


def idx(x, name):
    """position of x in the named list (0 when blank or not there)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(tr(x))},{name},0),0))'


def rate_of(x):
    """税率 / 比例 typed as 13% / 0.13 / 13 / "13%" → 0.13 ("" when empty or not a number)"""
    v = f'IF(ISNUMBER({x}),{x},IFERROR(VALUE(SUBSTITUTE({tr(x)},"%",""))/IF(ISNUMBER(FIND("%",{x}&"")),100,1),""))'
    return f'IF({tr(x)}="","",IF(ISNUMBER({v}),IF({v}>=1,{v}/100,{v}),""))'


def yes(x):
    """有 / 是 / ✓ / √ / Y → 1, anything else (空, 无, 否) → 0"""
    t = tr(x)
    return f'IF(OR({t}="有",{t}="是",{t}="✓",{t}="√",{t}="Y",{t}="y"),1,0)'


def mi_of(d):
    return f'(YEAR({d})*12+MONTH({d}))'


def prefix(ck, slot, ri):
    return f'((({ck})*1000+{slot})*100+{ri})*100000'


def best(code_name, pre, d):
    """the biggest code with this prefix and 生效日 ≤ d (0 when none)"""
    return f'_xlfn.MAXIFS({code_name},{code_name},">="&{pre},{code_name},"<="&({pre}+{d}))'


def code_index(name, codes):
    """1-based code of a text among fixed choices (0 = not one of them)"""
    f = '0'
    for i, t in reversed(list(enumerate(codes, 1))):
        f = f'IF({name}="{t}",{i},{f})'
    return f


def choose(i, texts):
    return f'IF({i}=0,"",CHOOSE({i},{",".join(chr(34) + t + chr(34) for t in texts)}))'
