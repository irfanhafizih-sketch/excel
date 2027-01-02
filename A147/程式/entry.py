"""录入本。公式的范围都从表头那行（第 4 行）开始到 EDGE，中间插行、删行、整行复制都接得上；不引用「上一行」，不写死行号。
每张流水表右边藏着几栏：有没有资料、单位是第几个、算数的日期和金额（不合格的行＝0），报表本只来取这些。"""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font, PatternFill
from openpyxl.workbook.defined_name import DefinedName
from lay import *
from sty import *

MAXD = 55153                                                          # 2050-12-31
pm = lambda k: f'{JC}!$B${PR[k]}'
jc = lambda k: f'{JC}!${B[k]}${T0}:${B[k]}${T0 + BN[k] - 1}'
span = lambda sh, k: f'{sh}!${C[sh][k]}$4:${C[sh][k]}${EDGE}'
norm = lambda x: f'SUBSTITUTE(SUBSTITUTE(SUBSTITUTE({x}&""," ",""),"(","（"),")","）")'                # 发票上的名称：空格、半角括号当一样
BAD = lambda x: f'ISNUMBER(FIND("*",{x}))+ISNUMBER(FIND("?",{x}))+ISNUMBER(FIND("~",{x}))>0'
OURS = f'{LK}!$B$20'
mt = lambda x, rng: f'IF({x}="",0,IFERROR(MATCH({x},{rng},0),IFERROR(MATCH(TRIM({x}&""),{rng},0),0)))'   # 基础资料里第几个
md = lambda x, sh: f'IF({x}="",0,IFERROR(MATCH(TRIM({x}&""),{span(sh, "键")},0)-1,0))'                  # 客户、供应商表里第几个


class Row:
    """r['日期'] → $B7；r.up('日期') → $B$4:$B7；r.n('数量') → N($H7)"""
    def __init__(s, sh, r):
        s.sh, s.r = sh, r

    def __getitem__(s, k):
        return f'${C[s.sh][k]}{s.r}'

    def up(s, k):
        return f'${C[s.sh][k]}$4:{s[k]}'

    def n(s, k):
        return f'N({s[k]})'

    def have(s):
        seg, cur = [], None
        for x in LED[s.sh] + [('', '', 0, '-')]:
            if x[3] == 'i':
                cur = (cur[0], x[0]) if cur else (x[0], x[0])
            elif cur:
                seg.append(cur); cur = None
        return f'=IF(COUNTA({",".join(f"{s[a]}:{s[b]}" for a, b in seg)})>0,1,0)'

    def on(s, f, z='""'):
        return f'=IF({s["有"]}=0,{z},{f})'

    def day(s, k='日期'):
        d = s[k]; return f'IF(ISNUMBER({d}),IF(AND({d}>={pm("启用")},{d}<{MAXD}),INT({d}),0),0)'

    def dates(s, early='"※早于开账日期，不会算"'):
        d = s['日期']; return [(f'{d}=""', '"※没填日期"'), (f'NOT(ISNUMBER({d}))', '"※日期是文字，请按 2027-1-5 这样填"'), (f'{d}<{pm("启用")}', early), (f'{d}>={MAXD}', '"※日期的年份不对"')]


def f_party(c, F, sh):
    k = 'ROW()-4'; kh = sh == KH; w, t = ('客户', '开票') if kh else ('供应商', '收票'); g, a = (XS, 'kx') if kh else (CG, 'gx'); fp, v = (XP, 1) if kh else (JP, 2)
    F['键'] = f'=TRIM({c["名"]}&"")'; F['票键'] = '=' + norm(f'IF(TRIM({c["票名"]}&"")="",{c["名"]},{c["票名"]})')
    z = lambda x: f'SUMIFS({span(ZJ, x)},{span(ZJ, a)},{k})'; plus, minus = (z('支'), z('收')) if kh else (z('收'), z('支'))
    F['现欠'] = c.on(f'ROUND({c.n("期初")}+SUMIFS({span(g, "额")},{span(g, "dx")},{k})+{plus}-{minus},2)')
    F['现票'] = c.on(f'ROUND({c.n("期票")}+SUMIFS({span(g, "票额")},{span(g, "dx")},{k})-SUMIFS({span(fp, "额")},{span(fp, "dx")},{k})-SUMIFS({span(SJ, "额")},{span(SJ, "dx")},{k},{span(SJ, "vx")},{v}),2)')
    first = lambda q: f'IFERROR(MATCH({c[q]},{span(sh, q)},0)+3,ROW())<ROW()'
    return [(f'{c["键"]}=""', '"※没填简称"'), (first('键'), '"※这个简称上面有了"'), (BAD(c['名']), '"※简称里不要用 * ? ~"'), (f'OR(ISTEXT({c["期初"]}),ISTEXT({c["期票"]}))', '"※期初要填数字"'), (f'ISTEXT({c["账期"]})', '"※账期填天数，只要数字"'),
            (f'AND({c["默票"]}<>"",{c["默票"]}<>"{t}",{c["默票"]}<>"不{t}")', f'"※只能选「{t}」「不{t}」"'), (first('票键'), '"△开票名称跟上面一样，税局发票会算给上面那个"'), (f'{c["默票"]}=""', f'"△没选要不要{t}，先当要{t}"')]


def f_goods(c, F, sh):
    xs = sh == XS; w, t, p = ('客户', '开票', KH) if xs else ('供应商', '收票', GY); n = c.n
    F['dx'] = '=' + md(c['单位名'], p); F['日'] = '=' + c.day(); F['金额'] = c.on(f'ROUND({n("数量")}*{n("单价")},2)'); F['额'] = f'=IF({c["日"]}=0,0,ROUND({n("金额")},2))'
    F['票额'] = f'=IF({c["额"]}=0,0,IF({c["票"]}="{t}",{c["额"]},IF({c["票"]}="不{t}",0,IF({c["dx"]}=0,{c["额"]},IF(INDEX({span(p, "默票")},{c["dx"]}+1)="不{t}",0,{c["额"]})))))'
    dup = 'COUNTIFS(' + ','.join(f'{c.up(k)},{c[k]}' for k in ('日', 'dx', '额', '数量')) + f',{c.up("品名")},{c["品名"]}&"",{c.up("规格")},{c["规格"]}&"",{c.up("单号")},{c["单号"]}&"")>1'
    return c.dates() + [(f'{c["单位名"]}=""', f'"※没选{w}"'), (f'{c["dx"]}=0', f'"※【{w}】表里没有这个{w}"'), (f'OR(ISTEXT({c["数量"]}),ISTEXT({c["单价"]}))', '"※数量、单价要填数字"'),
                        (f'AND({c["票"]}<>"",{c["票"]}<>"{t}",{c["票"]}<>"不{t}")', f'"※是否{t}：只能选「{t}」「不{t}」"'), (f'{c["品名"]}=""', '"△没填产品名称"'), (f'{c["额"]}=0', '"△金额是 0"'),
                        (f'ABS({n("金额")}-ROUND({n("数量")}*{n("单价")},2))>0.011', '"△金额不等于数量×单价"'), (dup, '"△跟上面一行一模一样，是不是录重了"')]


def f_fund(c, F):
    n, up = c.n, c.up; IX = lambda k, i: f'INDEX({jc(k)},{i})'; sx = c['sx']
    F['zx'], F['lx'], F['tx'], F['dz'] = ('=' + mt(c[a], jc(b)) for a, b in (('账户', '账户'), ('类别', '类别'), ('他', '他名'), ('对方', '账户')))
    F['kx'], F['gx'] = '=' + md(c['客户'], KH), '=' + md(c['供应商'], GY); q = IX('类性', c['lx'])
    F['sx'] = f'=IF({c["lx"]}=0,0,' + ''.join(f'IF({q}="{x}",{i},' for i, x in enumerate(SX, 1)) + '0)))' + ')'
    F['日'] = f'=IF({c["zx"]}=0,0,{c.day()})'; F['收'], F['支'] = (f'=IF({c["日"]}=0,0,ROUND({n(a)},2))' for a in ('收入', '支出'))
    F['余额'] = c.on(f'IF({c["zx"]}=0,"",ROUND(N({IX("账初", c["zx"])})+SUMIFS({up("收")},{up("zx")},{c["zx"]})-SUMIFS({up("支")},{up("zx")},{c["zx"]}),2))')
    who, i, o = f'COUNTA({c["客户"]}:{c["他"]})', n('收入'), n('支出'); need = lambda t: f'AND({IX("类对", c["lx"])}="{t}",{c[dict(zip(DX, ("客户", "供应商", "他")))[t]]}="")'
    pair = 'COUNTIFS(' + ','.join(f'{span(ZJ, a)[len(ZJ) + 1:]},{c[b]}' for a, b in (('日', '日'), ('zx', 'dz'), ('dz', 'zx'), ('收', '支'), ('支', '收'))) + ')=0'
    return c.dates() + [(f'{c["账户"]}=""', '"※没选公司账户"'), (f'{c["zx"]}=0', '"※账户不在【基础资料】"'), (f'{c["类别"]}=""', '"※没选收/支类别"'), (f'{c["lx"]}=0', '"※类别不在【基础资料】"'), (f'{sx}=0', '"※【基础资料】里这个类别没选属性"'),
                        (f'OR(ISTEXT({c["收入"]}),ISTEXT({c["支出"]}))', '"※金额要填数字"'), (f'AND({i}<>0,{o}<>0)', '"※收入、支出只能填一个"'), (f'AND({i}=0,{o}=0)', '"※没填金额"'), (f'OR({i}<0,{o}<0)', '"※不要填负数：退回的钱填到另一栏"'),
                        (f'{who}>1', '"※客户、供应商、其他往来只能选一个"'), (f'AND({c["客户"]}<>"",{c["kx"]}=0)', '"※【客户】表里没有这个客户"'), (f'AND({c["供应商"]}<>"",{c["gx"]}=0)', '"※【供应商】表里没有这个供应商"'), (f'AND({c["他"]}<>"",{c["tx"]}=0)', '"※其他往来单位不在【基础资料】"'),
                        (f'AND({c["对方"]}<>"",{c["dz"]}=0)', '"※对方账户不在【基础资料】"'), (f'AND({sx}=3,{who}>0)', '"※内部转账不用选客户、供应商"'), (f'AND({sx}=3,{c["对方"]}="")', '"△内部转账没写对方账户"'), (f'AND({sx}=3,{c["dz"]}={c["zx"]})', '"※对方账户不能是自己"'),
                        (f'AND({sx}<>3,{c["对方"]}<>"")', '"△写了对方账户，类别却不是内部转账"'), (f'IF({sx}=3,{pair},FALSE)', f'"△"&{c["对方"]}&"那一边还没录（同一天、同金额）"'),
                        (need('客户'), '"△没选客户，应收不会减"'), (need('供应商'), '"△没选供应商，应付不会减"'), (need('其他往来'), '"△没选其他往来单位"'),
                        (f'AND({sx}=1,{o}>0)', '"△收入类别填在支出栏（退款就没问题）"'), (f'AND({sx}=2,{i}>0)', '"△支出类别填在收入栏（退回来的就没问题）"'), (f'N({c["余额"]})<0', '"△账户余额是负数"')]


def f_inv(c, F, sh):
    n = c.n; xs = sh == XP; w = '客户' if xs else '供应商'; first = f'IFERROR(MATCH({c["号键"]},{span(sh, "号键")},0)+3,ROW())<ROW()'
    F['dx'] = '=' + md(c['单位名'], KH if xs else GY); F['号键'] = f'=TRIM({c["号"]}&"")'; F['日'] = f'=IF({c["号键"]}="",{c.day()},IF({first},0,{c.day()}))'
    F['额'], F['税'] = f'=IF({c["日"]}=0,0,ROUND({n("合计")},2))', f'=IF({c["日"]}=0,0,ROUND({n("税额")},2))'
    return c.dates(f'"※早于开账日期，不会算（以前的填在【{w}】的期初未{"开" if xs else "收"}票）"') + [
        (f'IF(ISNUMBER({c["号"]}),{c["号"]}>10^15,FALSE)', '"※号码变成数字了，后几位会丢：格子先设成「文本」再填"'), (f'AND({c["号键"]}<>"",{first})', '"※这个号码上面录过了，这一行不算"'),
        (f'{c["单位名"]}=""', '"※没选客户"' if xs else '"△没选供应商，只算在总数里"'), (f'{c["dx"]}=0', f'"※【{w}】表里没有这个{w}"'), (f'OR(ISTEXT({c["合计"]}),ISTEXT({c["税额"]}))', '"※金额要填数字"'), (f'{n("合计")}=0', '"※没填价税合计"'),
        (f'ABS({n("税额")})>ABS({n("合计")})', '"※税额比价税合计还大"'), (f'{c["号键"]}=""', '"△没填发票号码，录重了查不出来"')]


def f_tax(c, F):
    """电子税务局导出的表：表头那一行认出每一栏在第几栏，下面的行照最近的一行表头取"""
    R = f'{c["p1"]}:{c[f"p{N_FP}"]}'; hd = c['头']; row = c['行']
    F['头'] = f'=IF(AND(COUNTIF({R},"开票日期")>0,COUNTIF({R},"价税合计*")+COUNTIF({R},"金额")>0),ROW(),"")'; F['行'] = f'=LOOKUP(9E+15,{c.up("头")})'
    for k in FP_KEY:
        F[k] = f'=IF({hd}="",0,{find(k, R)})'
    at = lambda k: f'INDEX(${C[SJ][k]}$1:${C[SJ][k]}${EDGE},{row})'; V = lambda k: f'IF({at(k)}=0,"",INDEX({R},1,{at(k)}))'; on = lambda f, z='""': f'=IF(OR({c["有"]}=0,{hd}<>""),{z},{f})'; num = lambda x: f'IF(ISNUMBER({x}),{x},IFERROR(VALUE(SUBSTITUTE(TRIM({x}&""),",","")),0))'
    no, vx, dx, hs, nm = c['号'], c['vx'], c['dx'], c['hs'], c['对名']; raw = f'IF({at("pn")}=0,0,N(INDEX({R},1,{at("pn")})))'
    F['号'] = on(f'TRIM(IF({V("pn")}&""<>"",{V("pn")}&"",{V("pc")}&""&{V("po")}&""))'); F['旧号'] = on(f'TRIM({V("po")}&"")')
    F['vx'] = f'=IF(OR({no}="",{OURS}=""),0,IF({norm(V("ps"))}={OURS},1,IF({norm(V("pb"))}={OURS},2,0)))'; F['对名'] = f'=IF({vx}=1,{norm(V("pb"))},IF({vx}=2,{norm(V("ps"))},""))'
    def unit(sh, nmk):
        kw = f'LOOKUP(2,1/((LEN({nmk})>1)*ISNUMBER(FIND({nmk},{nm}))),ROW({nmk})-4)'
        return f'IF({c["手选"]}<>"",IFERROR(MATCH(TRIM({c["手选"]}&""),{span(sh, "键")},0)-1,0),IF({nm}="",0,IFERROR(MATCH({nm},{span(sh, "票键")},0)-1,IFERROR({kw},0))))'
    F['dx'] = f'=IF({vx}=0,0,IF({vx}=1,{unit(KH, "录_客户键")},{unit(GY, "录_供应商键")}))'
    F['首位'] = f'=IF({no}="",0,MATCH({no},{span(SJ, "号")[len(SJ) + 1:]},0))'; dv_ = V('pd'); t = f'LEFT(TRIM({dv_}&""),FIND(" ",TRIM({dv_}&"")&" ")-1)'
    F['日期'] = on(f'IF({no}="","",IF(ISNUMBER({dv_}),INT({dv_}),IFERROR(INT(DATEVALUE({t})),"认不出来")))')
    seen = lambda sh: f'ISNUMBER(MATCH({no},{span(sh, "号键")},0))+IF({c["旧号"]}="",0,ISNUMBER(MATCH({c["旧号"]},{span(sh, "号键")},0)))>0'
    F['hs'] = (f'=IF({vx}=0,0,IF(ISNUMBER(FIND("作废",{V("pz")})),-1,IF(COUNTIF({c.up("首位")},{c["首位"]})<>ROW()-2-{c["首位"]},-2,IF(IF({vx}=1,{seen(XP)},{seen(JP)}),-3,IF(NOT(ISNUMBER({c["日期"]})),-4,IF(OR({c["日期"]}<{pm("启用")},{c["日期"]}>={MAXD}),-5,1))))))')
    F['日'] = f'=IF({hs}=1,{c["日期"]},0)'; F['税'] = f'=IF({hs}=1,ROUND({num(V("pt"))},2),0)'; F['额'] = f'=IF({hs}=1,ROUND(IF({at("ph")}>0,{num(V("ph"))},{num(V("pj"))}+{num(V("pt"))}),2),0)'; F['张'] = f'=IF(AND({hs}=1,{c["首位"]}=ROW()-3),1,0)'
    F['向'] = f'=IF({vx}=1,"销项",IF({vx}=2,"进项",""))'; F['额显'] = f'=IF({vx}=0,"",{c["额"]})'; lst = lambda sh: f'INDEX({span(sh, "名")},{dx}+1)'; F['对应'] = f'=IF({dx}=0,"",IF({vx}=1,{lst(KH)},{lst(GY)})&"")'
    full = f'IF({vx}=1,INDEX({span(KH, "票键")},{dx}+1),INDEX({span(GY, "票键")},{dx}+1))'; diff = f'IF(MIN({at("pj")},{at("pt")},{at("ph")})=0,FALSE,ABS({num(V("pj"))}+{num(V("pt"))}-{num(V("ph"))})>0.05)'
    return [(f'{hd}<>""', '"（表头）"'), (f'{no}=""', '"（没有发票号码，不算）"'), (f'{raw}>10^15', '"※发票号码变成数字了，后几位丢了：重新导出来再贴"'), (f'{OURS}=""', '"※先到【基础资料】填开票名称，才分得出销项、进项"'), (f'{vx}=0', '"※销方、购方都不是我们公司：看【基础资料】的开票名称对不对"'),
            (f'{hs}=-1', '"（作废的，不算）"'), (f'{hs}=-2', '"（上面贴过了，不重复算）"'), (f'{hs}=-3', '"（手工录过了，不重复算）"'), (f'{hs}=-4', '"※开票日期认不出来，不算"'), (f'{hs}=-5', '"（开账日期以前的票，不算）"'),
            (f'AND({c["手选"]}<>"",{dx}=0)', f'IF({vx}=1,"※手选的不在【客户】表","※手选的不在【供应商】表")'), (f'{dx}=0', f'IF({vx}=1,"※对不上客户：左边手选，或补【客户】开票名称","△对不上供应商：货款请手选，费用票不用管")'),
            (f'AND({c["手选"]}="",{full}<>{nm})', '"△靠简称认的，看一眼对不对"'), (diff, '"△金额＋税额不等于价税合计"')]


def find(k, R):
    out = '0'
    for t in reversed(FP_KEY[k]):
        out = f'IFERROR(MATCH("{t}",{R},0),{out})'
    return out


def f_row(sh, r):
    c = Row(sh, r); F = {'有': c.have(), '序': c.on('ROW()-4')}
    Z = f_party(c, F, sh) if sh in (KH, GY) else f_goods(c, F, sh) if sh in (XS, CG) else f_fund(c, F) if sh == ZJ else f_inv(c, F, sh) if sh in (XP, JP) else f_tax(c, F)
    F['核对'] = c.on(chain(Z)); return F


def tip(sh):
    k = T0 + LEDGERS.index(sh); u, f, g, e = (f'{LK}!${x}${k}' for x in 'BFGD')
    return (f'="已用 "&{u}&" 行，带公式的还剩 "&MAX(0,{f}-{u})&" 行。"&IF({g}>0,"※有 "&{g}&" 行没有公式：把上面一整行复制下来再填。",IF({f}-{u}<=20,"△快用完了：选最后一整行（空白的）复制，往下选几百行粘贴。",IF({e}>0,"※有 "&{e}&" 行要改，看「核对」栏。","")))')


def _dv(ws, rng, src):
    if src == 'IF':
        v = C[SJ]['vx']; dv(ws, rng, f'IF(${v}{T0}=1,录_客户,录_供应商)')
    elif isinstance(src, (list, tuple)):
        dv(ws, rng, '"' + ','.join(src) + '"', True)
    elif src[0] == '~':
        dv(ws, rng, '"' + src[1:] + '"')
    else:
        dv(ws, rng, src, True)


def ledger(wb, sh, laid):
    spec = LED[sh]; t, note, frz = TITLE[sh]; vis = [x for x in spec if x[3] in 'ia']; L = C[sh]
    ws = sheet(wb, sh, t, note, [x[2] for x in vis], {KH: '30561E', GY: '806000', XS: '30561E', CG: '806000', XP: '7030A0', JP: '7030A0', SJ: '7030A0'}.get(sh, '1F4E79'), note_h=34, home=SM); last = vis[-1][0] if sh != SJ else f'p8'
    ws['A2'].alignment = al('left', True); ws.merge_cells(f'A2:{L[last]}2')
    for i, x in enumerate(spec, 1):
        if x[3] == 'h':
            head(ws, (4, i), x[1]); hide(ws, CL(i))
        else:
            head(ws, (4, i), x[1] or None, GREEN if x[3] == 'a' and x[0] not in ('序', '核对') else PURPLE if x[0][0] == 'p' else BLUE)
    if sh == SJ:
        R = f'${L["p1"]}$4:${L[f"p{N_FP}"]}$4'; head(ws, f'{L["头"]}4', '=ROW()')
        for k in FP_KEY:
            head(ws, f'{L[k]}4', '=' + find(k, R))
        put(ws, f'{L["p1"]}3', '↓ 从下面这一格开始贴，连表头一起', bold=True, color='C00000', box=False)
    ws.row_dimensions[3].height, ws.row_dimensions[4].height = 30, 17 * max(x[1].count('\n') + 1 for x in vis) + 10
    a = {KH: 'E', GY: 'E', XS: 'F', CG: 'F', ZJ: 'E', XP: 'D', JP: 'D', SJ: 'D'}[sh]; put(ws, 'A3', tip(sh), size=9, color='8B5E00', box=False, wrap=True); ws.merge_cells(f'A3:{a}3')
    tot = lambda k, f, p: put(ws, f'{L[k]}3', f, f'"{p}"#,##0.00;[Red]"{p}"-#,##0.00', 'right', True, SUB, 'C00000', size=9)
    own = lambda k: span(sh, k)[len(sh) + 1:]
    if sh == SJ:
        two = lambda v: f'FIXED(SUMIFS({own("额")},{own("vx")},{v}),2)'; put(ws, f'{L["额显"]}3', f'="算进来的：销项 "&{two(1)}&"　进项 "&{two(2)}', bold=True, size=9, color='C00000', box=False)
    if sh in (XS, CG, XP, JP):
        tot({XS: '金额', CG: '金额', XP: '合计', JP: '合计'}[sh], f'=ROUND(SUM({own("额")}),2)', '合计 ')
    if sh == ZJ:
        tot('收入', f'=ROUND(SUMIFS({own("收")},{own("sx")},"<>3"),2)', '收入 '); tot('支出', f'=ROUND(SUMIFS({own("支")},{own("sx")},"<>3"),2)', '支出 '); tot('余额', f'=ROUND(SUM({jc("账初")})+SUM({own("收")})-SUM({own("支")}),2)', '总额 ')
        put(ws, f'{L["客户"]}3', f'=IF(ABS(SUMIFS({own("收")},{own("sx")},3)-SUMIFS({own("支")},{own("sx")},3))<0.005,"收入、支出不含内部转账。","※内部转账转入、转出差 "&FIXED(SUMIFS({own("收")},{own("sx")},3)-SUMIFS({own("支")},{own("sx")},3),2)&"，有一边没录")', size=9, color='8B5E00', box=False); marks(ws, f'{L["客户"]}3')
    if sh in (KH, GY):
        tot('现欠', f'=ROUND(SUM({own("现欠")}),2)', ''); tot('现票', f'=ROUND(SUM({own("现票")}),2)', '')
    st = Stamp(ws); dark = ('核对', '金额', '余额', '现欠', '现票', '对应', '额显')
    for r in range(T0, T0 + laid):
        F = f_row(sh, r)
        for i, x in enumerate(spec, 1):
            f = x[4] if len(x) > 4 else None; h = x[5] if len(x) > 5 else 'right' if f and f[0] == '#' else 'center'; v = F.get(x[0]); assert (x[3] == 'i') == (v is None), (sh, x[0])
            st(r, i, v, i, fmt=f, h=h, bg=IN if x[3] == 'i' else AUTO, color=None if x[3] == 'i' or x[0] in dark else '7F7F7F')
        if sh == SJ:
            ws.row_dimensions[r].height = 15.75                         # 贴进来的字有换行，行高不要跟着变
    for x in vis:
        if len(x) > 6:
            _dv(ws, f'{L[x[0]]}{T0}:{L[x[0]]}{EDGE}', x[6])
    k = L['核对']; marks(ws, f'{k}{T0}:{k}{EDGE}'); marks(ws, 'A3'); ws.freeze_panes = frz; ws.print_title_rows = '4:4'
    return ws


def base(wb):
    n = max(s['z'] for s in SECTIONS); W = [13, 40, 46] + [2.5] * (n - 3)
    for s in SECTIONS:
        for i, x in enumerate(s['cols']):
            W[s['a'] - 1 + i] = x[2]
    ws = sheet(wb, JC, '基础资料 · 先填这一张', '黄色格子要填。账户、类别、其他往来、部门接着往下写就行，别的表的下拉会自动多出来；已经用过的名称不要改。这一张不用插行，接着空白行写。', W, '7030A0', home=False); st = Stamp(ws)
    for a, b, t in [(1, 3, '公司设置')] + [(s['a'], s['z'], s['t']) for s in SECTIONS]:
        for i in range(a, b + 1):
            head(ws, (3, i), None)
        ws.merge_cells(start_row=3, end_row=3, start_column=a, end_column=b); head(ws, (3, a), t, size=11)
    for i, t in enumerate(('项目', '填这里', '说明'), 1):
        head(ws, (4, i), t)
    for k, t, v, f, d in PARAM:
        r = PR[k]; put(ws, f'A{r}', t, bold=True, bg=AUTO); put(ws, f'B{r}', v, f, 'left' if k != '启用' else 'center', True, IN, 'C00000', wrap=k in ('说明', '收款')); put(ws, f'C{r}', d, size=9, color='8B5E00', wrap=True)
    chk = {
        '账核': lambda q: [(f'{q("账户")}=""', f'IF(COUNTA({q("账类")}:{q("账启")})>0,"※没填账户名称","")'), (f'COUNTIF({jc("账户")[len(JC) + 1:]},{q("账户")})>1', '"※名称重复了"'), (f'{q("账户")}&""<>TRIM({q("账户")}&"")', '"※名称前后有空格，删掉"'), (BAD(q('账户')), '"※名称里不要用 * ? ~"'), (f'OR(ISTEXT({q("账初")}),ISTEXT({q("账启")}))', '"※期初、日期要填数字"')],
        '类核': lambda q: [(f'{q("类别")}=""', f'IF(COUNTA({q("类性")}:{q("类对")})>0,"※没填类别名称","")'), (f'COUNTIF({jc("类别")[len(JC) + 1:]},{q("类别")})>1', '"※名称重复了"'), (f'{q("类别")}&""<>TRIM({q("类别")}&"")', '"※名称前后有空格，删掉"'), (BAD(q('类别')), '"※名称里不要用 * ? ~"'), (f'{q("类性")}=""', '"※没选属性"'), (f'AND({q("类性")}="内部转账",{q("类对")}<>"")', '"△内部转账不用选谁"')],
        '他核': lambda q: [(f'{q("他名")}=""', f'IF(COUNTA({q("他类")}:{q("他备")})>0,"※没填名称","")'), (f'COUNTIF({jc("他名")[len(JC) + 1:]},{q("他名")})>1', '"※名称重复了"'), (f'{q("他名")}&""<>TRIM({q("他名")}&"")', '"※名称前后有空格，删掉"'), (BAD(q('他名')), '"※名称里不要用 * ? ~"'), (f'ISTEXT({q("他初")})', '"※期初要填数字"')]}
    z = lambda k, x: f'SUMIFS({span(ZJ, x)},{span(ZJ, k)},ROW()-4)'
    auto = {'账余': lambda q: f'=IF({q("账户")}="","",ROUND(N({q("账初")})+{z("zx", "收")}-{z("zx", "支")},2))', '他余': lambda q: f'=IF({q("他名")}="","",ROUND(N({q("他初")})+{z("tx", "支")}-{z("tx", "收")},2))'}
    for s in SECTIONS:
        for i, x in enumerate(s['cols']):
            c = s['a'] + i; head(ws, (4, c), x[1], GREEN if x[3] == 'a' and x[0][-1] == '余' else BLUE); k, kind = x[0], x[3]; fmt = x[4] if len(x) > 4 else None; h = x[5] if len(x) > 5 else 'right' if fmt and fmt[0] == '#' else 'center'; pos = sum(y[3] == 'i' for y in s['cols'][:i])
            for j in range(s['n']):
                r = T0 + j; q = lambda y, r=r: f'${B[y]}{r}'
                v = '=ROW()-4' if kind == 'n' else '=' + chain(chk[k](q)) if k in chk else auto[k](q) if k in auto else s['data'][j][pos] if j < len(s['data']) and pos < len(s['data'][j]) else None
                st(r, c, v, k, fmt=fmt, h=h, bg=IN if kind == 'i' else AUTO, color='7F7F7F' if kind == 'n' else None)
            if len(x) > 6:
                _dv(ws, f'{CL(c)}{T0}:{CL(c)}{T0 + s["n"] - 1}', x[6])
            if k in chk:
                marks(ws, f'{CL(c)}{T0}:{CL(c)}{T0 + s["n"] - 1}')
    ws.row_dimensions[3].height, ws.row_dimensions[4].height = 24, 48
    for k in PR:                                                            # 左边几格字多，七行一样高，右边的账户才不会高高低低
        ws.row_dimensions[PR[k]].height = 30
    ws.freeze_panes = 'A5'; nm = lambda n, ref: wb.defined_names.__setitem__(n, DefinedName(n, attr_text=ref))
    for n, k in LISTS.items():
        nm(n, f'{JC}!${B[k]}${T0}:INDEX({jc(k)},IFERROR(LOOKUP(1,0/({jc(k)}<>""),ROW({jc(k)}))-{T0 - 1},1))')
    for sh, n in ((KH, '录_客户'), (GY, '录_供应商')):
        u = f'{LK}!$B${T0 + LEDGERS.index(sh)}'; [nm(n + t, f'INDEX({span(sh, k)},2):INDEX({span(sh, k)},1+MAX(1,{u}))') for t, k in (('', '名'), ('键', '键'))]        # 从表头那行数起，第一行前面插行也接得上
    return ws


def links(wb):
    ws = wb.create_sheet(LK); ws.sheet_state = 'hidden'; ws['A1'].value = '报表本来这里看录入本用到第几行。不要改。'
    for i, t in enumerate(['表', '用到第几行', '能进报表的行', '※ 行', '△ 行', '铺了公式的行', '没有公式的行', '报表取数上限', '有资料的行'], 1):
        ws.cell(4, i).value = t
    for i, sh in enumerate(LEDGERS):
        r = T0 + i; h, v, k, c = span(sh, '有'), span(sh, VALID[sh]), span(sh, '核对'), span(sh, KEYCOL[sh])
        ws[f'A{r}'].value = sh; ws[f'B{r}'].value = f'=IFERROR(LOOKUP(1,0/(ISNUMBER({h})*({h}<>0)),ROW({h}))-4,0)'; ws[f'C{r}'].value = f'=COUNTIF({v},">0")'; ws[f'D{r}'].value = f'=COUNTIF({k},"※*")'; ws[f'E{r}'].value = f'=COUNTIF({k},"△*")'
        ws[f'F{r}'].value = f'=MAX(0,IFERROR(MATCH(9E+15,{h}),1)-1)'; ws[f'G{r}'].value = f'=MAX(0,SUMPRODUCT(({c}<>"")*NOT(ISNUMBER({h})))-1)'; ws[f'H{r}'].value = CAP[sh]; ws[f'I{r}'].value = f'=COUNTIF({h},">0")'
    ws['A15'].value, ws['B15'].value = '基础资料 ※', '=' + '+'.join(f'COUNTIF({jc(k)},"※*")' for k in ('账核', '类核', '他核'))
    for i, (k, t, *_) in enumerate(PARAM):                                 # 报表本来这里拿公司设置，【基础资料】插了行也不会错位
        ws[f'A{LK0 + i}'].value = t; ws[f'B{LK0 + i}'].value = f'=N({pm(k)})' if k == '启用' else f'={pm(k)}&""'
    ws['A20'].value, ws['B20'].value = '我们公司的开票名称', '=' + norm(f'IF(TRIM({pm("票名")}&"")="",{pm("公司")},{pm("票名")})')
    return ws


class Guide:
    def __init__(s, wb, title, note):
        s.ws = sheet(wb, SM, title, note, [22, 28, 74, 13, 13, 13, 13], '1F3864', home=False); s.r = 3; s.ws.row_dimensions[3].height = 6

    def sec(s, t):
        s.r += 1; ws = s.ws
        for c in range(1, 8):
            ws.cell(s.r, c).fill = BLUE
        put(ws, f'A{s.r}', t, bold=True, size=11, color='FFFFFF', bg=BLUE, box=False); ws.row_dimensions[s.r].height = 22; s.r += 1

    def row(s, a, b, c, to=None):
        ws, r = s.ws, s.r; put(ws, f'A{r}', a, bold=True, wrap=True); put(ws, f'B{r}', b, wrap=True); put(ws, f'C{r}', c, wrap=True)
        for x in 'DEFG':
            ws[f'{x}{r}'].border = BOX
        ws.merge_cells(f'C{r}:G{r}'); ws.row_dimensions[r].height = 17 * max(1, -(-len(c) * 2 // 112), -(-len(b) * 2 // 27), -(-len(a) * 2 // 21)) + 5; s.r += 1
        if to:
            link(ws, f'A{r}', to, a); ws[f'A{r}'].border = BOX; ws[f'A{r}'].alignment = al('left', True, 1)

    def caps(s, notes):
        ws = s.ws
        for i, t in enumerate(['录入界面', '说明', '', '铺了公式', '已经用到', '报表取数上限', '还能录'], 1):
            head(ws, (s.r, i), t)
        ws.merge_cells(f'B{s.r}:C{s.r}'); s.r += 1
        for i, sh in enumerate(LEDGERS):
            k, r = T0 + i, s.r; put(ws, f'A{r}', sh, bold=True); put(ws, f'B{r}', notes.get(sh, '')); put(ws, f'C{r}', None); ws.merge_cells(f'B{r}:C{r}')
            for a, f in (('D', f'={LK}!$F${k}'), ('E', f'={LK}!$B${k}'), ('F', f'={LK}!$H${k}'), ('G', f'={LK}!$H${k}-{LK}!$B${k}')):
                put(ws, f'{a}{r}', f, '#,##0;[Red]-#,##0;0', 'right')
            ws.conditional_formatting.add(f'G{r}', FormulaRule(formula=[f'G{r}<F{r}*0.1'], font=Font(color='FFC00000', bold=True), fill=PatternFill(bgColor='FFFFD7D7'))); s.r += 1


def guide(wb):
    g = Guide(wb, '注塑制造财务模板 · 录入本（资金台帐＋购销＋发票＋往来款）', '这一本只管录，黄色格子要填、灰色是公式。报表全在另一本「' + REPORT_FILE[:-5] + '」，两本放在同一个文件夹。'); s, w = g.sec, g.row
    s('一、怎么用')
    w('第 1 步', '填【基础资料】', '公司名称、开票名称、开账日期；账户和期初余额；收支类别已经先放了常用的，可以改、可以加。', JC)
    w('第 2 步', '填【客户】【供应商】', '一个单位一行：简称、开票名称、账期、平常要不要开票（收票），还有开账那天的欠款和没开（没收）的票。', KH)
    w('第 3 步', '每天录', '送货录【销售明细】，进料录【采购明细】，收钱付钱录【资金台帐】，发票录【销项发票】【进项发票】或贴【税局发票】。')
    w('第 4 步', '看报表', '存盘，关掉这一本 → 打开报表本 → 点「更新」。资金日报、应收应付、对账单、发票跟进都自动出来。')
    s('二、每张表录什么')
    w(XS, '日期、单号、客户、产品名称、规格、单位、数量、单价', '金额自动算（数量×单价，含税）。退货、扣款把数量填负数；模具费、运费也录在这里，数量填 1。', XS)
    w(CG, '日期、单号、供应商、产品名称、规格、单位、数量、单价', '原料、色母、包材、外协加工都录在这里。退货把数量填负数。', CG)
    w(ZJ, '日期、账户、类别、收入或支出', '收货款选「客户」，付货款选「供应商」，应收应付自动减。房租、工资这些费用不用选单位。预收、预付也一样选客户、供应商，欠款会变成负数，以后送货、进货自动抵掉。', ZJ)
    w('账户之间互转', '录两行', '转出账户一行「支出」，转入账户一行「收入」，两行类别都选「内部转账」，对方账户互相写上。这样每个账户的明细跟银行流水一笔对一笔。')
    w('借款、押金、员工借支', '选「其他往来」', '先在【基础资料】第三块登记名称。报表本【其他往来】看得到谁欠谁多少。')
    w('客户拿货款抵我们欠他的钱', '录两行', '先在【基础资料】加一个账户叫「抵账」，再录两行：一行收入选客户、一行支出选供应商，金额一样。')
    s('三、发票：有的导出来、有的手工录')
    w('要不要开票', '按每一笔分', '同一个客户有的开票、有的不开票：平常的做法选在【客户】表，个别不一样的在【销售明细】那一行选「开票」或「不开票」。采购、收票也一样。以后改了【客户】表的做法，以前没单独选的那些行也会跟着变；要照旧的，先在那几行选好。')
    w('能导出明细的', '贴【税局发票】', '电子税务局「全量发票查询」导出的表，连表头整张贴。销项、进项贴在同一张，自动分；发票基础信息、发票明细两种格式都认得。对不上单位的会标 ※，在左边手选一次，或者把开票名称填进【客户】【供应商】。', SJ)
    w('外包会计给不出明细的', '手工录【销项发票】【进项发票】', '一张票一行：日期、号码、单位、价税合计。同一张票又贴了、又手工录了，按发票号码只算一次。', XP)
    w('内账和外账的差别', '看报表本【销项发票汇总】【进项发票汇总】', '每个月：全部销售多少、要开票多少、不开票多少、已经开了多少、还差多少没开，可以直接拿去跟外包会计对。')
    s('四、颜色和符号')
    w('淡黄色', '要填', '灰色是公式，不要在里面打字。'); w('※ 红字', '错了，要改', '没填日期、单位没登记、收入支出都填了……不改，这一行可能不进报表。'); w('△ 黄字', '提醒', '看一下，没问题就不用管。')
    s('五、行数：铺了多少、能录多少'); two = '流水：铺的公式约两个月，报表一年以上'
    g.caps({KH: '一个客户一行', GY: '一个供应商一行', XS: two, CG: two, ZJ: two, XP: two, JP: two, SJ: two + '；贴明细时一张票可能有好几行'})
    s('六、怎么扩展、插行、删行')
    w('公式快用完', '复制最后一行', '选最后一整行（空白的那行）→ 复制 → 往下选几百行 → 粘贴。公式、格式、下拉、隐藏的辅助栏都会带下去。最后留一行空白，下次再复制。')
    w('中间插行', '插入复制的单元格', '复制旁边一整行 → 右键「插入复制的单元格」→ 改内容。只插空白行会没有公式，第 3 行会提醒。')
    w('删行', '整行删', '右键整行删除就行，序号、余额自动接上。')
    w('※ 插行、删行之前', '先关掉报表本', '两本同时开着的时候插行、删行，报表本的取数位置会一起被挪走，数就错位。报表本首页会变红；碰到了就关掉报表本、不要存，再重新打开。')
    w('快到报表上限', '在报表本扩', '报表本首页会提醒还剩几行，并写明哪一张「取_…」要扩：取消隐藏 → 选最后一整行复制 → 往下粘贴几千行 → 再隐藏。然后把这一本隐藏的「_联动」H 栏改成新的行数。')
    w('换年度', '不用重新建', '接着往下录。报表本首页选年度、日期，就能看任何一年、任何一段。')
    s('七、注意')
    w('文件名和位置', '不要改', '两本要在同一个文件夹，整个文件夹可以搬到别的电脑、U 盘。改了文件名的话，在报表本点「数据 → 编辑链接 → 更改源」重新选。')
    w('不要做', '', '不要在表头上面插行、不要插删整栏、不要改工作表名称。要排序，连同右边一起排整行。')
    w('金额', '一律含税', '购销、应收应付、对账单都用含税金额。发票的税额只放在发票那几张表当参考。')
    return g


def build_entry(wb, laid=None):
    laid = {**LAID, **(laid or {})}; guide(wb); base(wb)
    for sh in LEDGERS:
        ledger(wb, sh, laid[sh])
    links(wb); return wb
