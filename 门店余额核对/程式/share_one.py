import os, re, sys
sys.path.insert(0, os.path.join(os.path.dirname(os.path.abspath(__file__)), '../../门业出纳往来财务模板/程式'))
from shared import share_sheet as _ss
from xml.sax.saxutils import escape
CELL = re.compile(r'<c r="([A-Z]+)(\d+)"((?: [a-zA-Z]+="[^"]*")*)><f>([^<]*)</f><v ?/?>(?:</v>)?</c>')
def _col(c):
    n = 0
    for x in c: n = n * 26 + ord(x) - 64
    return n
def fill_values(xml, v):
    miss = [0]
    def rep(m):
        x = v.get((int(m[2]), _col(m[1]))); at = re.sub(r' t="[^"]*"', '', m[3])
        if x is None: return f'<c r="{m[1]}{m[2]}"{at} t="str"><f>{m[4]}</f><v></v></c>'
        if isinstance(x, str): return f'<c r="{m[1]}{m[2]}"{at} t="str"><f>{m[4]}</f><v>{escape(x)}</v></c>'
        return f'<c r="{m[1]}{m[2]}"{at}><f>{m[4]}</f><v>{int(x) if x == int(x) else repr(x)}</v></c>'
    out, n = CELL.subn(rep, xml); assert n == len(re.findall(r'<f>', xml)), (n, len(re.findall(r'<f>', xml)))
    return out
def share_sheet(xml): return _ss(xml)[0]
