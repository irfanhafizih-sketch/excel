"""Formula pieces shared by the entry book and the report book of A103.

Month index ("月序") = YEAR*12 + MONTH.  Vehicles (车辆表) work month by month:
  fixed monthly costs (保险、融资利息、GPS及管理费、司机底薪、其他) count for every month from MAX(起月, 开账月) to 止月
  (起月 = 启用日期 or 购置日期 or 开账月; 止月 = MIN(停用, 处置) month, inclusive).
  Depreciation: base = 原值×(1−残值率), D = ROUND(base/L, 2) a month from the month after 购置 (or 开账月, the later one); 开账前已提
  (pu, worked out as D × months before 开账, can be typed over) comes off first; R = ⌈(base−pu)/D⌉ months are left, the last one gets
  the remainder (adj = base−pu−D·R ≤ 0); nothing after 处置 month.
  cumdep(x) = pu + D·MAX(0, MIN(x, last, dm) − s0 + 1) + (last ≤ x and last ≤ dm) · adj."""


def esc(x):
    """lookup value with Excel wildcards switched off (names may contain * ? ~)"""
    return f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x},"~","~~"),"*","~*"),"?","~?")'


def tr(x):
    return f'TRIM({x}&"")'


def idx(x, name):
    """position of x in the named list (0 when blank or not there)"""
    return f'IF({tr(x)}="",0,IFERROR(MATCH({esc(tr(x))},{name},0),0))'


def ym(d):
    return f'(YEAR({d})*12+MONTH({d}))'


def chain(x, names, other='0'):
    """text → its position in names (1-based), other when it is none of them"""
    f = other
    for i in range(len(names), 0, -1):
        f = f'IF({x}="{names[i - 1]}",{i},{f})'
    return f


def pct(x):
    return f'IF(ISNUMBER({x}),IF({x}>1,{x}/100,{x}),0)'


def norm_months(x):
    """旺季月份 text ("1,2,3,10" / "1，2、3") → ",1,2,3,10," ("" when blank)"""
    s = f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({tr(x)},"，",","),"、",",")," ",""),"　","")'
    return f'IF({tr(x)}="","",","&{s}&",")'


def cumdep(x, pu, D, s0, last, dm, R, adj):
    """accumulated depreciation at the end of month index x (x ≥ the month bought)"""
    return (f'({pu}+IF({R}>0,{D}*MAX(0,MIN({x},{last},{dm})-{s0}+1)+IF(AND({last}<={x},{last}<={dm}),{adj},0),0))')


def dep_in(x, D, s0, last, dm, R, adj):
    """depreciation of month index x"""
    return (f'IF({R}>0,IF(AND({s0}<={x},{x}<=MIN({last},{dm})),{D},0)+IF(AND({x}={last},{last}<={dm}),{adj},0),0)')
