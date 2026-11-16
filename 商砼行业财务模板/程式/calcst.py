"""Formula pieces shared by the 商砼 entry book and report book."""
from layoutst import N_MON, USES, USE_ALIAS, UNITS


def esc(x):
    """lookup value with Excel wildcards switched off (names may contain * ? ~)"""
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def tr(x):
    return f'TRIM({x}&"")'


def idx(x, name):
    """position of x in the named list (0 when blank or not there)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(tr(x))},{name},0),0))'


def rate_of(x):
    """rate typed as 5% / 0.05 / 5 / "5%" → 0.05; 1 (and 100%) = 100% (付款比例常常是 100%); "" when empty or not a number"""
    v = f'IF(ISNUMBER({x}),{x},IFERROR(VALUE(SUBSTITUTE({tr(x)},"%",""))/IF(ISNUMBER(FIND("%",{x}&"")),100,1),""))'
    return f'IF({tr(x)}="","",IF(ISNUMBER({v}),IF({v}>1,{v}/100,{v}),""))'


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


def item_of(code, name):
    """原材料 position: the code first, then the name; 0 when neither fits"""
    k = esc(skey(code))
    byname = f'IF({tr(name)}="",0,IFERROR(MATCH({esc(tr(name))},材料名键,0),0))'
    return f'IF({tr(code)}="",{byname},IFERROR(MATCH({k},材料编码键,0),{byname}))'


def item_one(x):
    """原材料 position from one cell that holds a code or the name"""
    return item_of(x, x)


def use_code(x):
    """成本中心: 1 生产 … 5 销售费用, −1 not known, 0 blank"""
    fixed = code_of(x, USES, USE_ALIAS)
    return f'IF({tr(x)}="",0,IF({fixed}>0,{fixed},-1))'


def wfac(u):
    """公斤 per unit for weight units (吨 1000, 公斤 1, 斤 0.5); 0 for other units"""
    out = '0'
    for name, f in reversed(list(UNITS.items())):
        out = f'IF(EXACT({tr(u)},"{name}"),{f},{out})'
    return out


def price_at(prefix, d):
    """the 价格表 key found for a prefix ((项目序×1000＋对象序)×1E5) at date d: the latest 起用日期 ≤ d (0 when none)"""
    return f'_xlfn.MAXIFS(价格键,价格键,">"&({prefix}),价格键,"<="&({prefix})+{d})'


def price_of(key):
    return f'INDEX(价格单价,MATCH({key},价格键,0))'
