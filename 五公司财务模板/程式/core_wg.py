"""报表本的底稿（都隐藏）。「取_…」逐格引用录入本；「_库存」把所有进出库按日期排好、移动加权平均算成本；「_往来」每个单位的应收应付；「_科目」「_利润」「_资负」五家公司的数。
报表只从这里取，不直接连录入本做汇总。

库存同时算两条线：v＝公司自己的成本；w＝集团成本（内部买来的按卖方原来的成本带过来）。合并利润表的抵销数就是两条线的差，所以内部买来又加工、又卖掉一部分也算得对。
期间码 p：0 不算（没公司、早于启用日）、1 今年以前、2 今年到上个月、3 选的这个月、4 以后。"""
from openpyxl.workbook.defined_name import DefinedName
from lay_wg import *
from sty import *

FR = range(1, NC + 1)


class Book:
    def __init__(self, wb, ext):
        self.wb, self.ext = wb, ext

    def src(self, sheet, ref):
        return f"'[1]{sheet}'!{ref}" if self.ext else f'{sheet}!{ref}'

    def name(self, n, ref):
        assert n not in self.wb.defined_names, n
        self.wb.defined_names[n] = DefinedName(n, attr_text=ref)

    def hidden(self, name, note):
        ws = self.wb.create_sheet(name); ws.sheet_state = 'hidden'; ws['A1'].value = note
        return ws


class Mirror:
    """cols: (键, 表头, 来源栏, 公式函数, 't' 文字／'n' 数字)。名称＝前缀_键，范围只到用到的那一行"""
    def __init__(self, bk, sheet, pre, source, cap, cols):
        ws = self.ws = bk.hidden(sheet, '算到第几行')
        line = 5 + LEDGERS.index(source)
        self.L = {'a': 'A', **{c[0]: CL(i) for i, c in enumerate(cols, 2)}}
        end = BOUND + 4
        for a, v in dict(A2='录入本已用', A3='取数上限', B1='=MIN($B$2,$B$3)', B2=f'=MAX(0,N({bk.src(LK, f"$B${line}")}))', B3=f'=COUNT($A$5:$A${end})', D2='录入本有几行', D3='这里取到几行', E2=f'=N({bk.src(LK, f"$C${line}")})', E3=f'=COUNTIF({pre}_a,">0")',
                         D1=f'取数表：逐格引用录入本【{source}】，不要在这里填东西。快满时：选最后一整行复制，往下粘贴几千行。').items():
            ws[a].value = v
        head(ws, 'A4', '有')
        for c in cols:
            head(ws, f'{self.L[c[0]]}4', c[1])
        for k, L_ in self.L.items():
            bk.name(f'{pre}_{k}', f'{sheet}!${L_}$5:INDEX({sheet}!${L_}$5:${L_}${end},MAX(1,{sheet}!$B$1))')
        for r in range(5, 5 + cap):
            ws[f'A{r}'].value = f'=IF(ROW()-4>$B$2,0,{bk.src(source, HAS[source] + str(r))})'
            v = {k: f'${L_}{r}' for k, L_ in self.L.items()}
            for key, _, sc, fn, typ in cols:
                if sc:
                    s = bk.src(source, f'{sc}{r}')
                    f = f'=IF($A{r}=0,"",TRIM({s}&""))' if typ == 't' else f'=IF($A{r}=0,0,N({s}))'
                else:
                    f = '=' + fn(v, r)
                ws[f'{self.L[key]}{r}'].value = f


PER = lambda d, co: f'IF(OR({co}=0,{d}<启用日),0,IF({d}<年初,1,IF({d}<月初,2,IF({d}<=月末,3,4))))'
P = ('p', '期间', None, lambda v, r: PER(v['rq'], v['co']), 'n')
YM = ('ym', '年月', None, lambda v, r: f'IF({v["p"]}=0,0,YEAR({v["rq"]})*100+MONTH({v["rq"]}))', 'n')
RW = 'ROW()-4'
UP = lambda v, k, r: f'{v[k][:-len(str(r))]}$5:{v[k]}'
PARTY = lambda x: f'IF({x}=0,999,{x})'
run = lambda k, src, L: (k, '累计', None, (lambda v, r: f'N(${L}{r - 1})+{v[src]}'), 'n')


def ledger_cols(cols):
    """累计栏要知道自己在哪一栏"""
    L = {c[0]: CL(i) for i, c in enumerate(cols, 2)}
    return [run(c[0], c[2], L[c[0]]) if c[1] == '累计' else c for c in cols]


def mirrors(bk, caps):
    c = C[ZJ]
    fl = [('rq', '日期', c['日期'], None, 'n'), ('zh', '账户', c['账户'], None, 't'), ('lb', '类别', c['类别'], None, 't'), ('zy', '摘要', c['摘要'], None, 't'), ('dh', '单号', c['单号'], None, 't'), ('sr', '收入', c['收入'], None, 'n'), ('zc', '支出', c['支出'], None, 'n'),
          ('dw', '往来单位', c['单位'], None, 't'), ('df', '对方账户', c['对方'], None, 't'), ('co', '公司序', c['co'], None, 'n'), ('zx', '账户序', c['zx'], None, 'n'), ('gm', '归码', c['gm'], None, 'n'), ('sx', '属性码', c['sx'], None, 'n'), ('dx', '单位序', c['dx'], None, 'n'), ('dc', '对方公司序', c['dc'], None, 'n'),
          P, YM, ('je', '收减支', None, lambda v, r: f'IF({v["p"]}=0,0,ROUND({v["sr"]}-{v["zc"]},2))', 'n'), ('gk', '科目键', None, lambda v, r: f'IF({v["p"]}=0,0,{v["co"]}*100+IF({v["gm"]}=0,4,{v["gm"]}))', 'n'),
          ('ak', '往来键', None, lambda v, r: f'IF(OR({v["p"]}=0,{v["gm"]}<1,{v["gm"]}>2),0,{v["gm"]}*10^4+{v["co"]}*10^3+{PARTY(v["dx"])})', 'n'),
          ('nk', '内部往来键', None, lambda v, r: f'IF(OR({v["p"]}=0,{v["gm"]}<>22),0,{v["co"]}*10+IF({v["dc"]}=0,{v["co"]},{v["dc"]}))', 'n'),
          ('nb', '内部收支', None, lambda v, r: f'IF(AND({v["p"]}>0,{v["dx"]}>=1,{v["dx"]}<={NC},{v["gm"]}>=12,{v["gm"]}<=21),1,0)', 'n'),
          ('zk', '账户期间', None, lambda v, r: f'IF({v["p"]}=0,0,{v["zx"]}*10+{v["p"]})', 'n'), ('sk', '属性期间', None, lambda v, r: f'IF({v["p"]}=0,0,({v["co"]}*10+IF({v["sx"]}=0,1,{v["sx"]}))*10+{v["p"]})', 'n'),
          ('lk', '类别期间', None, lambda v, r: f'IF({v["p"]}=0,0,({v["co"]}*100+IFERROR(MATCH({v["lb"]},类别表,0),0))*10+{v["p"]})', 'n'),
          ('dz', '对账', None, lambda v, r: f'IF({v["ak"]}=0,0,IF(AND({v["ak"]}=对_键,{v["rq"]}>=对_起,{v["rq"]}<=对_止),{v["rq"]}*10^5+{RW},0))', 'n'),
          ('qf', '明细', None, lambda v, r: f'IF(OR({v["p"]}=0,{v["p"]}=4),0,IF(AND({v["p"]}>=明_低,OR(明_公司=0,{v["co"]}=明_公司),OR(明_户=0,{v["zx"]}=明_户),OR(明_性=0,{v["sx"]}=明_性)),1,0))', 'n'), ('qn', '累计', 'qf')]
    Mirror(bk, '取_资金', '资', ZJ, caps[ZJ], ledger_cols(fl))
    KEY = lambda d, co, stage, od, io='0', off='0': f'({d}-40000)*10^10+{co}*10^9+{stage}*10^8+({od})*10^3+{io}*10^2+{off}'
    def need(side):                                          # 这一行还有多少没票：到票先冲最早的
        q, i = ('采', '进') if side == 2 else ('销', '出')
        return [('fk', '要票键', None, lambda v, r: f'IF(OR({v["p"]}=0,{v["p"]}=4,{v["lx"]}="无票"),0,{v["co"]}*10^3+{PARTY(v["dx"])})', 'n'), ('od', '先后', None, lambda v, r: f'IF({v["fk"]}=0,0,{v["rq"]}*10^5+{RW})', 'n'),
                ('mp', '还没票', None, lambda v, r: f'IF(OR({v["fk"]}=0,{v["je"]}<=0),0,ROUND(MAX(0,MIN({v["je"]},SUMIF(期_pk,{side}*10^4+{v["fk"]},期_mp)+SUMIFS({q}_je,{q}_fk,{v["fk"]},{q}_od,"<="&{v["od"]})-SUMIF({i}_fk,{v["fk"]},{i}_je))),2))', 'n'),
                ('qf', '缺票明细', None, lambda v, r: f'IF(AND({v["mp"]}>0,票_边={side},OR(票_公司=0,{v["co"]}=票_公司)),1,0)', 'n'), ('qn', '累计', 'qf')]
    c = C[CG]
    Mirror(bk, '取_采购', '采', CG, caps[CG], ledger_cols([
        ('rq', '日期', c['日期'], None, 'n'), ('dw', '供应商', c['供应商'], None, 't'), ('dh', '单号', c['单号'], None, 't'), ('hp', '货品', c['货品'], None, 't'), ('sl', '数量', c['数量'], None, 'n'), ('dj', '单价', c['单价'], None, 'n'), ('je', '含税', c['含税'], None, 'n'), ('lx', '发票', c['发票'], None, 't'),
        ('cb', '成本', c['成本'], None, 'n'), ('se', '进项', c['进项'], None, 'n'), ('co', '公司序', c['co'], None, 'n'), ('dx', '单位序', c['dx'], None, 'n'), ('hx', '货品序', c['hx'], None, 'n'), ('kc', '管库存', c['kc'], None, 'n'), P, YM,
        ('ke', '库存键', None, lambda v, r: f'IF(OR({v["p"]}=0,{v["kc"]}=0),"",{KEY(v["rq"], v["co"], 1, RW)})', 'n'),
        ('fy', '进费用', None, lambda v, r: f'IF(OR({v["p"]}=0,{v["kc"]}=1),0,{v["co"]})', 'n'), ('ck', '发票类型键', None, lambda v, r: f'IF({v["p"]}=0,0,({v["co"]}*10+IF({v["lx"]}="专票",1,IF({v["lx"]}="普票",2,3)))*10+{v["p"]})', 'n'),
        ('ak', '应付键', None, lambda v, r: f'IF({v["p"]}=0,0,2*10^4+{v["co"]}*10^3+{PARTY(v["dx"])})', 'n'), ('dz', '对账', None, lambda v, r: f'IF({v["ak"]}=0,0,IF(AND({v["ak"]}=对_键,{v["rq"]}>=对_起,{v["rq"]}<=对_止),{v["rq"]}*10^5+{RW},0))', 'n')] + need(2)))
    c = C[XS]
    Mirror(bk, '取_销售', '销', XS, caps[XS], ledger_cols([
        ('rq', '日期', c['日期'], None, 'n'), ('dw', '客户', c['客户'], None, 't'), ('dh', '单号', c['单号'], None, 't'), ('hp', '货品', c['货品'], None, 't'), ('sl', '数量', c['数量'], None, 'n'), ('dj', '单价', c['单价'], None, 'n'), ('je', '含税', c['含税'], None, 'n'), ('nx', '内外', c['内外'], None, 't'), ('lx', '发票', c['发票'], None, 't'),
        ('sr', '收入', c['收入'], None, 'n'), ('se', '销项', c['销项'], None, 'n'), ('co', '公司序', c['co'], None, 'n'), ('dx', '单位序', c['dx'], None, 'n'), ('hx', '货品序', c['hx'], None, 'n'), ('kc', '管库存', c['kc'], None, 'n'), ('bk', '买方抵扣', c['bk'], None, 'n'), P, YM,
        ('nb', '内部买方', None, lambda v, r: f'IF(AND({v["p"]}>0,{v["dx"]}>=1,{v["dx"]}<={NC},{v["dx"]}<>{v["co"]}),{v["dx"]},0)', 'n'), ('ck', '内外键', None, lambda v, r: f'IF({v["p"]}=0,0,{v["co"]}*10+IF({v["nx"]}="出口",2,1))', 'n'),
        ('pk', '发票类型键', None, lambda v, r: f'IF({v["p"]}=0,0,({v["co"]}*10+IF({v["lx"]}="专票",1,IF({v["lx"]}="普票",2,3)))*10+{v["p"]})', 'n'),
        ('k0', '出库键', None, lambda v, r: f'IF(OR({v["p"]}=0,{v["kc"]}=0),"",{KEY(v["rq"], v["co"], 3, RW)})', 'n'), ('nc', '内部货', None, lambda v, r: f'IF(AND({v["nb"]}>0,{v["kc"]}=1),1,0)', 'n'), ('nn', '累计', 'nc'),
        ('k1', '调入键', None, lambda v, r: f'IF({v["nc"]}=0,"",{KEY(v["rq"], v["co"], 3, RW, "1")})', 'n'),
        ('ak', '应收键', None, lambda v, r: f'IF({v["p"]}=0,0,10^4+{v["co"]}*10^3+{PARTY(v["dx"])})', 'n'), ('bp', '买方应付键', None, lambda v, r: f'IF({v["nb"]}=0,0,2*10^4+{v["nb"]}*10^3+{v["co"]})', 'n'), ('bf', '买方要票键', None, lambda v, r: f'IF(OR({v["nb"]}=0,{v["p"]}=4,{v["lx"]}="无票"),0,{v["nb"]}*10^3+{v["co"]})', 'n'),
        ('dz', '对账', None, lambda v, r: f'IF({v["ak"]}=0,0,IF(AND(OR({v["ak"]}=对_键,{v["bp"]}=对_键),{v["rq"]}>=对_起,{v["rq"]}<=对_止),{v["rq"]}*10^5+{RW},0))', 'n')] + need(1)))
    c = C[JG]
    Mirror(bk, '取_加工', '加', JG, caps[JG], ledger_cols([
        ('r0', '日期(录)', c['日期'], None, 'n'), ('dh', '单号', c['单号'], None, 't'), ('lx', '类型', c['类型'], None, 't'), ('ah', '领货', c['领货'], None, 't'), ('aq', '领数', c['领数'], None, 'n'), ('bh', '产货', c['产货'], None, 't'), ('bq', '产数', c['产数'], None, 'n'), ('xs', '系数', c['系数'], None, 'n'), ('fe', '加工费', c['加工费'], None, 'n'),
        ('c0', '公司(录)', c['co'], None, 'n'), ('ax', '领货序', c['ax'], None, 'n'), ('bx', '产货序', c['bx'], None, 'n'),
        ('dk', '单键', None, lambda v, r: f'IF(OR({v["c0"]}=0,{v["dh"]}=""),"",{v["c0"]}&"|"&{v["dh"]})', 't'), ('fr', '第一行', None, lambda v, r: f'IF({v["dk"]}="",0,MATCH({v["dk"]},加_dk,0))', 'n'),
        ('co', '公司序', None, lambda v, r: f'IF(OR({v["fr"]}=0,{RW}-{v["fr"]}>99),0,{v["c0"]})', 'n'), ('rq', '日期', None, lambda v, r: f'IF({v["co"]}=0,0,INDEX(加_r0,{v["fr"]}))', 'n'), P, YM,
        ('am', '领用计', None, lambda v, r: f'IF(OR({v["p"]}=0,{v["ax"]}=0,{v["aq"]}=0),0,IF(INDEX(货品管,{v["ax"]})=0,0,1))', 'n'), ('bm', '产出计', None, lambda v, r: f'IF(OR({v["p"]}=0,{v["bx"]}=0,{v["bq"]}<=0),0,IF(INDEX(货品管,{v["bx"]})=0,0,1))', 'n'),
        ('wt', '权重', None, lambda v, r: f'IF({v["bm"]}=0,0,{v["bq"]}*IF({v["xs"]}<=0,1,{v["xs"]}))', 'n'), ('tw', '整单权重', None, lambda v, r: f'IF({v["p"]}=0,0,SUMIF(加_fr,{v["fr"]},加_wt))', 'n'),
        ('cw', '累计占比', None, lambda v, r: f'IF({v["bm"]}=0,0,SUMIF({UP(v, "fr", r)},{v["fr"]},{UP(v, "wt", r)})/{v["tw"]})', 'n'), ('pw', '前面占比', None, lambda v, r: f'IF({v["bm"]}=0,0,MAX(0,{v["cw"]}-{v["wt"]}/{v["tw"]}))', 'n'),
        ('of', '整单加工费', None, lambda v, r: f'IF(OR({v["p"]}=0,{v["tw"]}=0),0,ROUND(SUMIFS(加_fe,加_fr,{v["fr"]},加_p,">0"),2))', 'n'), ('fc', '资本化加工费', None, lambda v, r: f'IF({v["fr"]}={RW},{v["of"]},0)', 'n'),
        ('k0', '领用键', None, lambda v, r: f'IF({v["am"]}=0,"",{KEY(v["rq"], v["co"], 2, v["fr"], "0", f"({RW}-{v["fr"]})")})', 'n'), ('k1', '产出键', None, lambda v, r: f'IF({v["bm"]}=0,"",{KEY(v["rq"], v["co"], 2, v["fr"], "1", f"({RW}-{v["fr"]})")})', 'n'),
        ('qf', '明细', None, lambda v, r: f'IF(AND({v["fr"]}={RW},{v["p"]}>=工_低,{v["p"]}<=3,{v["p"]}>0,OR(工_公司=0,{v["co"]}=工_公司)),1,0)', 'n'), ('qn', '累计', 'qf')]))
    c = C[GZ]
    Mirror(bk, '取_工资', '薪', GZ, caps[GZ], [
        ('rq', '日期', c['日期'], None, 'n'), ('co', '公司序', c['co'], None, 'n'), ('yt', '用途码', c['yt'], None, 'n'), ('yf', '应发', c['应发'], None, 'n'), ('gs', '个人社保', c['个社'], None, 'n'), ('ge', '个税', c['个税'], None, 'n'), ('sf', '实发', c['实发'], None, 'n'), ('qs', '公司社保', c['公社'], None, 'n'), ('zc', '总成本', c['总额'], None, 'n'), P, YM,
        ('gk', '科目键', None, lambda v, r: f'IF({v["p"]}=0,0,{v["co"]}*100+IF({v["yt"]}=0,17,{v["yt"]}))', 'n')])
    c = C[GD]
    idx = lambda d: f'(YEAR({d})*12+MONTH({d}))'
    cum = lambda T: lambda v, r: f'IF({v["bp"]}=0,0,MIN({v["ke"]},{v["yt"]}+{v["yz"]}*MAX(0,MIN({T},IF({v["zd"]}=0,10^6,{idx(v["zd"])}))-{v["qi"]})))'
    gd = [('co', '公司序', c['co'], None, 'n'), ('rq', '购入日期', c['日期'], None, 'n'), ('yv', '原值', c['原值'], None, 'n'), ('se', '进项', c['进项'], None, 'n'), ('dx', '单位序', c['dx'], None, 'n'), ('cz', '残值率', c['残值'], None, 'n'), ('ms', '月数', c['月数'], None, 'n'), ('y0', '已提(录)', c['已提'], None, 'n'), ('ut', '用途码', c['yt'], None, 'n'), ('zd', '处置日期', c['处置'], None, 'n'), ('yz', '月折旧', c['月折'], None, 'n'),
          ('bp', '购入期间', None, lambda v, r: f'IF(OR({v["co"]}=0,{v["rq"]}=0,{v["yv"]}<=0),0,IF({v["rq"]}<启用日,9,{PER(v["rq"], v["co"])}))', 'n'),       # 9＝启用前就有
          ('zp', '处置期间', None, lambda v, r: f'IF(OR({v["bp"]}=0,{v["zd"]}=0),0,{PER(v["zd"], v["co"])})', 'n'), ('zy', '处置年月', None, lambda v, r: f'IF({v["zp"]}=0,0,YEAR({v["zd"]})*100+MONTH({v["zd"]}))', 'n'),
          ('yt', '启用前已提', None, lambda v, r: f'IF({v["bp"]}=9,{v["y0"]},0)', 'n'), ('ke', '最多提到', None, lambda v, r: f'IF({v["bp"]}=0,0,MAX({v["yt"]},ROUND({v["yv"]}*(1-{v["cz"]}),2)))', 'n'),
          ('qi', '从哪个月后起提', None, lambda v, r: f'IF({v["bp"]}=0,0,IF({v["bp"]}=9,{idx("启用日")}-1,{idx(v["rq"])}))', 'n'),
          ('gk', '科目键', None, lambda v, r: f'IF({v["bp"]}=0,0,{v["co"]}*100+{v["ut"]})', 'n'), ('ak', '应付键', None, lambda v, r: f'IF(OR({v["bp"]}=0,{v["bp"]}=9),0,2*10^4+{v["co"]}*10^3+{PARTY(v["dx"])})', 'n'), ('hj', '应付额', None, lambda v, r: f'IF({v["ak"]}=0,0,ROUND({v["yv"]}+{v["se"]},2))', 'n'),
          ('zc', '处置时已提', None, lambda v, r: f'IF({v["zp"]}=0,0,{cum(idx(v["zd"]))(v, r)})', 'n'), ('d', '本月止累计', None, lambda v, r: f'INDEX({v["d0"]}:{v["d12"]},看月+1)', 'n'), ('e', '上月止累计', None, lambda v, r: f'INDEX({v["d0"]}:{v["d12"]},看月)', 'n'),
          ('dz', '对账', None, lambda v, r: f'IF({v["ak"]}=0,0,IF(AND({v["ak"]}=对_键,{v["rq"]}>=对_起,{v["rq"]}<=对_止),{v["rq"]}*10^5+{RW},0))', 'n')]
    gd += [(f'd{m}', f'{m}月止累计', None, cum(f'(年度*12+{m})'), 'n') for m in range(13)]
    Mirror(bk, '取_固资', '固', GD, caps[GD], gd)
    c = C[FL]
    akf = lambda k: lambda v, r: f'IF(OR({v["p"]}=0,{v[k]}<1,{v[k]}>2),0,{v[k]}*10^4+{v["co"]}*10^3+{PARTY(v["dx"])})'
    Mirror(bk, '取_分录', '分', FL, caps[FL], [
        ('rq', '日期', c['日期'], None, 'n'), ('zy', '摘要', c['摘要'], None, 't'), ('je', '金额', c['金额'], None, 'n'), ('jm', '借码', c['jm'], None, 'n'), ('dm', '贷码', c['dm'], None, 'n'), ('dx', '单位序', c['dx'], None, 'n'), ('c0', '公司(录)', c['co'], None, 'n'), ('co', '公司序', None, lambda v, r: f'IF(OR({v["jm"]}=0,{v["dm"]}=0),0,{v["c0"]})', 'n'), P, YM,
        ('jk', '借键', None, lambda v, r: f'IF({v["p"]}=0,0,{v["co"]}*100+{v["jm"]})', 'n'), ('dk', '贷键', None, lambda v, r: f'IF({v["p"]}=0,0,{v["co"]}*100+{v["dm"]})', 'n'), ('aj', '借往来', None, akf('jm'), 'n'), ('ad', '贷往来', None, akf('dm'), 'n'),
        ('nb', '内部收支', None, lambda v, r: f'IF(AND({v["p"]}>0,{v["dx"]}>=1,{v["dx"]}<={NC}),1,0)', 'n'),
        ('dz', '对账', None, lambda v, r: f'IF(AND({v["p"]}>0,OR({v["aj"]}=对_键,{v["ad"]}=对_键),{v["aj"]}<>{v["ad"]},{v["rq"]}>=对_起,{v["rq"]}<=对_止),{v["rq"]}*10^5+{RW},0)', 'n')])
    for sheet, pre, sh in (('取_进项', '进', JX), ('取_销项', '出', XX)):
        c = FP
        Mirror(bk, sheet, pre, sh, caps[sh], [
            ('rq', '日期', c['日期'], None, 'n'), ('j0', '价税合计', c['金额'], None, 'n'), ('s0', '税额', c['税额'], None, 'n'), ('kd', '票种', c['kd'], None, 'n'), ('c0', '公司', c['co'], None, 'n'), ('dx', '单位序', c['dx'], None, 'n'), ('co', '公司序', None, lambda v, r: f'IF({v["a"]}=1,{v["c0"]},0)', 'n'), P,
            ('je', '计入', None, lambda v, r: f'IF(OR({v["p"]}=0,{v["p"]}=4),0,{v["j0"]})', 'n'), ('se', '计入税额', None, lambda v, r: f'IF(OR({v["p"]}=0,{v["p"]}=4),0,{v["s0"]})', 'n'), ('fk', '票键', None, lambda v, r: f'IF(OR({v["p"]}=0,{v["p"]}=4),0,{v["co"]}*10^3+{PARTY(v["dx"])})', 'n'),
            ('sk', '税键', None, lambda v, r: f'IF({v["p"]}=0,0,({v["co"]}*10+{v["kd"]})*10+{v["p"]})', 'n')])


def bases(bk):
    ws = bk.hidden('取_基础', '取数表：公司、账户、类别、往来单位、货品、参数（逐格引用录入本【基础资料】）')
    x = lambda k, r: bk.src(JC, f'{B[k]}{r}')
    for a, t in dict(A='序', B='公司', C='全称', D='纳税人', F='账户公司序', G='账户', H='账户期初', J='类别', K='属性', L='归到', N='单位', P='货品', Q='货类', R='单位', S='管库存', U='参数').items():
        head(ws, f'{a}4', t)
    for i in range(N_DW):
        r = T0 + i; ws[f'A{r}'].value = i + 1; ws[f'N{r}'].value = f'=TRIM({x("单位", r)}&"")'
    for r in range(T0, T0 + NC):
        ws[f'B{r}'].value = f'=TRIM({x("简称", r)}&"")'; ws[f'C{r}'].value = f'={x("全称", r)}&""'; ws[f'D{r}'].value = f'={x("纳税", r)}&""'
    for r in range(T0, T0 + N_ACC):
        ws[f'F{r}'].value = f'=IFERROR(MATCH({x("账公司", r)}&"",$B${T0}:$B${T0 + NC - 1},0),0)'; ws[f'G{r}'].value = f'=TRIM({x("账户", r)}&"")'; ws[f'H{r}'].value = f'=N({x("账期初", r)})'
    for r in range(T0, T0 + N_LB):
        ws[f'J{r}'].value = f'=TRIM({x("类别", r)}&"")'; ws[f'K{r}'].value = f'={x("属性", r)}&""'; ws[f'L{r}'].value = f'={x("归到", r)}&""'
    for r in range(T0, T0 + N_HP):
        ws[f'P{r}'].value = f'=TRIM({x("货品", r)}&"")'; ws[f'Q{r}'].value = f'={x("货类", r)}&""'; ws[f'R{r}'].value = f'={x("货单", r)}&""'; ws[f'S{r}'].value = f'=IF(OR(P{r}="",{x("管", r)}&""="否"),0,1)'
    ws['U5'].value = f'=N({bk.src(JC, "C" + str(P_["启用"]))})'; ws['U6'].value = f'=N({bk.src(JC, "C" + str(P_["天数"]))})'
    for n, c, k in (('公司表', 'B', NC), ('公司全称', 'C', NC), ('纳税表', 'D', NC), ('账户公司', 'F', N_ACC), ('账户表', 'G', N_ACC), ('账户期初', 'H', N_ACC), ('类别表', 'J', N_LB), ('类别属性', 'K', N_LB), ('单位表', 'N', N_DW), ('货品表', 'P', N_HP), ('货品类', 'Q', N_HP), ('货品单位', 'R', N_HP), ('货品管', 'S', N_HP)):
        bk.name(n, f'取_基础!${c}$5:${c}${4 + k}')
    for n, c, k in (('选账户', 'G', N_ACC), ('选单位', 'N', N_DW)):
        rg = f'取_基础!${c}$5:${c}${4 + k}'; bk.name(n, f'取_基础!${c}$5:INDEX({rg},MAX(1,IFERROR(LOOKUP(1,0/({rg}<>""),ROW({rg}))-4,1)))')
    bk.name('启用日', '取_基础!$U$5'); bk.name('提醒天数', '取_基础!$U$6')
    # 期初
    ws = bk.hidden('取_期初', '取数表：期初数据（逐格引用录入本【期初数据】）')
    y = lambda k, r: bk.src(QC, f'{Q_[k]}{r}')
    for a, t in dict(A='科目', H='公司序', I='单位序', J='应收', K='应付', L='没开票', M='没到票', N='应收键', O='应付键', P='要票键', Q='票额', S='公司序', T='货品序', U='数量', V='金额', W='库存键').items():
        head(ws, f'{a}4', t)
    for k, *_ in QKM:
        r = QR[k]; ws[f'A{r}'].value = k
        for i in FR:
            ws.cell(r, 1 + i).value = f'=N({bk.src(QC, CL(1 + i) + str(r))})'
    for r in range(T0, T0 + N_WQ):
        ws[f'H{r}'].value = f'=N({y("往序", r)})'; ws[f'I{r}'].value = f'=N({y("单序", r)})'
        for a, k in zip('JKLM', ('应收', '应付', '没开', '没到')):
            ws[f'{a}{r}'].value = f'=IF($H{r}=0,0,N({y(k, r)}))'
        ws[f'N{r}'].value = f'=IF($H{r}=0,0,10^4+$H{r}*10^3+IF($I{r}=0,999,$I{r}))'; ws[f'O{r}'].value = f'=IF($H{r}=0,0,2*10^4+$H{r}*10^3+IF($I{r}=0,999,$I{r}))'
    for i in range(N_WQ):                                    # 没票的期初：上半段是没开（边 1），下半段是没到（边 2）
        r, s = T0 + i, T0 + N_WQ + i
        ws[f'P{r}'].value, ws[f'Q{r}'].value = f'=N{r}', f'=L{r}'; ws[f'P{s}'].value, ws[f'Q{s}'].value = f'=O{r}', f'=M{r}'
    for r in range(T0, T0 + N_HQ):
        ws[f'S{r}'].value = f'=N({y("存序", r)})'; ws[f'T{r}'].value = f'=N({y("货序", r)})'; ws[f'U{r}'].value = f'=N({y("存数", r)})'; ws[f'V{r}'].value = f'=N({y("存额", r)})'
        ws[f'W{r}'].value = f'=IF(OR($S{r}=0,$T{r}=0,$U{r}<=0),"",$S{r}*10^9+(ROW()-4)*10^3)'
    for n, c, k in (('期_ak', 'N', N_WQ), ('期_ys', 'J', N_WQ), ('期_bk', 'O', N_WQ), ('期_yf', 'K', N_WQ), ('期_pk', 'P', 2 * N_WQ), ('期_mp', 'Q', 2 * N_WQ), ('期_co', 'S', N_HQ), ('期_hx', 'T', N_HQ), ('期_sl', 'U', N_HQ), ('期_je', 'V', N_HQ), ('期_ke', 'W', N_HQ)):
        bk.name(n, f'取_期初!${c}$5:${c}${4 + k}')
    # 日期
    ws = bk.hidden('_算', '日期：看哪一年哪一月（首页选，空着＝最近一次录的月份）')
    S = [('末录日', 'MAX(启用日,43831,资_rq,采_rq,销_rq,加_rq,薪_rq,分_rq)'), ('年度', 'IF(N(首页!$C$4)>=2000,首页!$C$4,YEAR(末录日))'), ('看月', 'IF(AND(N(首页!$C$5)>=1,N(首页!$C$5)<=12),首页!$C$5,IF(年度=YEAR(末录日),MONTH(末录日),12))'), ('月初', 'DATE(年度,看月,1)'), ('月末', 'DATE(年度,看月+1,0)'), ('年初', 'DATE(年度,1,1)')]
    for i, (n, f) in enumerate(S, 3):
        ws[f'A{i}'].value, ws[f'B{i}'].value = n, '=' + f; bk.name(n, f'_算!$B${i}')


KC = 'ky k t n co hx dq wl g gj pr q0 v0 w0 iv iw q1 v1 w1 uv uw ov ow od p ym ck cv cw qq'.split()
KH = dict(ky='原始键', k='排好的键', t='种类', n='来源行', co='公司序', hx='货品序', dq='数量变化', wl='外来金额', g='公司货品', gj='第几次', pr='前一次在第几行', q0='原数量', v0='原金额', w0='原集团金额', iv='入库金额', iw='入库集团金额', q1='结存数量', v1='结存金额', w1='结存集团金额',
          uv='出去的成本', uw='出去的集团成本', ov='整单领用', ow='整单领用集团', od='加工单第一行', p='期间', ym='年月', ck='成本种类键', cv='营业成本', cw='集团营业成本', qq='不够')


def stock(bk, cap):
    """种类：10 期初、11 采购、20 领用、21 产出、30 销售、31 内部调入。先卖后买的，补进来时把少算的成本补进营业成本，结存金额不会变负数。"""
    ws = bk.hidden('_库存', '有几笔')
    L = {k: CL(i) for i, k in enumerate(KC, 1)}
    end = BOUND + 4
    ws['B1'].value = f'=COUNT($A$5:$A${end})'; ws['A2'].value, ws['B2'].value = '要几行', '=$J$2'; ws['A3'].value, ws['B3'].value = '铺了几行', f'=COUNT($D$5:$D${end})'
    ws['D1'].value = '所有进出库按日期排好（同一天：采购→加工→销售；公司照基础资料的先后）。快满时：选最后一整行复制，往下粘贴几千行。'
    for i, (t, f) in enumerate([('期初', 'IFERROR(MATCH(9E+15,期_ke),0)'), ('采购', '取_采购!$B$1'), ('领用', '取_加工!$B$1'), ('产出', '取_加工!$B$1'), ('销售', '取_销售!$B$1'), ('调入', 'MAX(销_nn)')]):
        c = CL(5 + i); ws[f'{c}3'].value = t; ws[f'{c}2'].value = '=' + f + (f'+{CL(4 + i)}$2' if i else '')
    for k in KC:
        head(ws, f'{L[k]}4', KH[k])
        bk.name(f'库_{k}', f'_库存!${L[k]}$5:INDEX(_库存!${L[k]}$5:${L[k]}${end},MAX(1,_库存!$B$1))')
    for r in range(5, 5 + cap):
        v = {k: f'${L_}{r}' for k, L_ in L.items()}; a = {k: f'${L_}{r - 1}' for k, L_ in L.items()}
        before = lambda k: f'INDEX(${L[k]}$4:${L[k]}{r - 1},{v["pr"]})'
        on = lambda f, z=0: f'=IF({v["k"]}=0,{z},{f})'
        i = 'ROW()-4'
        F = dict(
            ky=f'=IF({i}>$J$2,"",IF({i}<=$E$2,INDEX(期_ke,{i}),IF({i}<=$F$2,INDEX(采_ke,{i}-$E$2),IF({i}<=$G$2,INDEX(加_k0,{i}-$F$2),IF({i}<=$H$2,INDEX(加_k1,{i}-$G$2),IF({i}<=$I$2,INDEX(销_k0,{i}-$H$2),INDEX(销_k1,MATCH({i}-$I$2,销_nn,0))))))))',
            k=f'=IF({i}>$B$1,0,SMALL($A$5:$A${end},{i}))',
            t=on(f'IF({v["k"]}<10^10,10,IF(MOD(INT({v["k"]}/10^8),10)=1,11,MOD(INT({v["k"]}/10^8),10)*10+INT({v["k"]}/100)-INT({v["k"]}/1000)*10))'),
            n=on(f'MOD(INT({v["k"]}/1000),10^5)+{v["k"]}-INT({v["k"]}/100)*100'),
            co=on(f'IF({v["t"]}=31,INDEX(销_nb,{v["n"]}),MOD(INT({v["k"]}/10^9),10))'),
            hx=on(f'IF({v["t"]}=10,INDEX(期_hx,{v["n"]}),IF({v["t"]}=11,INDEX(采_hx,{v["n"]}),IF({v["t"]}=20,INDEX(加_ax,{v["n"]}),IF({v["t"]}=21,INDEX(加_bx,{v["n"]}),INDEX(销_hx,{v["n"]})))))'),
            dq=on(f'IF({v["t"]}=10,INDEX(期_sl,{v["n"]}),IF({v["t"]}=11,INDEX(采_sl,{v["n"]}),IF({v["t"]}=20,-INDEX(加_aq,{v["n"]}),IF({v["t"]}=21,INDEX(加_bq,{v["n"]}),IF({v["t"]}=30,-1,1)*INDEX(销_sl,{v["n"]})))))'),
            wl=on(f'IF({v["t"]}=10,INDEX(期_je,{v["n"]}),IF({v["t"]}=11,INDEX(采_cb,{v["n"]}),IF({v["t"]}=31,INDEX(销_je,{v["n"]})-INDEX(销_bk,{v["n"]}),0)))'),
            g=on(f'{v["co"]}*1000+{v["hx"]}'),
            gj=on(f'{v["g"]}*10^5+COUNTIF(${L["g"]}$5:{v["g"]},{v["g"]})'),
            pr=on(f'IF(MOD({v["gj"]},10^5)=1,0,MATCH({v["gj"]}-1,${L["gj"]}$4:${L["gj"]}{r - 1},0))'),
            q0=on(f'IF({v["pr"]}=0,0,{before("q1")})'), v0=on(f'IF({v["pr"]}=0,0,{before("v1")})'), w0=on(f'IF({v["pr"]}=0,0,{before("w1")})'),
            ov=on(f'IF({v["od"]}=0,0,IF({v["od"]}={a["od"]},{a["ov"]},0)+IF({v["t"]}=20,{v["uv"]},0))'), ow=on(f'IF({v["od"]}=0,0,IF({v["od"]}={a["od"]},{a["ow"]},0)+IF({v["t"]}=20,{v["uw"]},0))'),
            od=on(f'IF(INT({v["t"]}/10)=2,MOD(INT({v["k"]}/1000),10^5),0)'),
            q1=on(f'ROUND({v["q0"]}+{v["dq"]},4)'),
            p=on(f'IF({v["t"]}=10,0,IF({v["t"]}=11,INDEX(采_p,{v["n"]}),IF({v["t"]}<30,INDEX(加_p,{v["n"]}),INDEX(销_p,{v["n"]}))))'),
            ym=on(f'IF({v["t"]}=10,0,YEAR(INT({v["k"]}/10^10)+40000)*100+MONTH(INT({v["k"]}/10^10)+40000))'),
            ck=on(f'{v["co"]}*10+IF({v["t"]}=20,2,1)'),
            qq=on(f'IF(AND({v["q1"]}<0,OR({v["t"]}=20,{v["t"]}=30)),1,0)'))
        alloc = lambda o: f'ROUND(({o}+INDEX(加_of,{v["n"]}))*INDEX(加_cw,{v["n"]}),2)-ROUND(({o}+INDEX(加_of,{v["n"]}))*INDEX(加_pw,{v["n"]}),2)'
        above = lambda k: f'IF({v["od"]}={a["od"]},{a[k]},0)'
        F['iv'] = on(f'IF(OR({v["t"]}=20,{v["t"]}=30),0,IF({v["t"]}=21,{alloc(above("ov"))},{v["wl"]}))')
        F['iw'] = on(f'IF(OR({v["t"]}=20,{v["t"]}=30),0,IF({v["t"]}=21,{alloc(above("ow"))},IF({v["t"]}=31,ROUND({a["uw"]}+{v["wl"]}-INDEX(销_sr,{v["n"]}),2),{v["wl"]})))')
        for z, w0, iw, u in (('v1', 'v0', 'iv', 'uv'), ('w1', 'w0', 'iw', 'uw')):
            F[z] = on(f'IF({v["q1"]}<=0,0,IF(OR({v["t"]}=20,{v["t"]}=30),IF({v["q0"]}<=0,0,ROUND({v[w0]}*{v["q1"]}/{v["q0"]},2)),IF({v["q0"]}<0,ROUND(({v[w0]}+{v[iw]})*{v["q1"]}/{v["dq"]},2),ROUND({v[w0]}+{v[iw]},2))))')
            F[u] = on(f'ROUND({v[w0]}+{v[iw]}-{v[z]},2)')
        F['cv'] = on(f'IF({v["t"]}=20,IF(INDEX(加_tw,{v["n"]})>0,0,{v["uv"]}),{v["uv"]})')
        F['cw'] = on(f'IF({v["t"]}=20,IF(INDEX(加_tw,{v["n"]})>0,0,{v["uw"]}),IF({v["t"]}=30,IF(INDEX(销_nb,{v["n"]})>0,0,{v["uw"]}),{v["uw"]}))')
        for k, f in F.items():
            ws[f'{L[k]}{r}'].value = f
    return ws


wl = lambda i, s, e: CL(3 + (i - 1) * 4 + (0 if s == '收' else 2) + e)      # 往来表：第 i 家、收／付、年初／期末 在哪一栏


def parties(bk):
    """每个单位 × 五家公司：应收年初、应收期末、应付年初、应付期末"""
    ws = bk.hidden('_往来', '每个往来单位一行；最后一行是没登记的单位')
    head(ws, 'A4', '序'); head(ws, 'B4', '单位')
    last = T0 + N_DW
    T = [('应收', 0), ('应收', 1), ('应付', 0), ('应付', 1)]
    for i in FR:
        for j, (s, e) in enumerate(T):
            c = CL(3 + (i - 1) * 4 + j); head(ws, f'{c}4', f'{i}{s}{"期末" if e else "年初"}')
            side = 1 if s == '应收' else 2
            for r in range(T0, last + 1):
                k = f'({side * 10000 + i * 1000}+$A{r})'
                def q(p, a, b):
                    return f'SUMIFS({p}_{a},{p}_{b},{k},{p}_p,{chr(34) + "<=3" + chr(34) if e else 1})'
                if side == 1:
                    f = f'SUMIF(期_ak,{k},期_ys)+{q("销", "je", "ak")}-{q("资", "je", "ak")}'
                else:
                    f = f'SUMIF(期_bk,{k},期_yf)+{q("采", "je", "ak")}+{q("销", "je", "bp")}+{q("资", "je", "ak")}+SUMIFS(固_hj,固_ak,{k},固_bp,{chr(34) + "<=3" + chr(34) if e else 1})'
                f += ('+' if side == 1 else '-') + q('分', 'je', 'aj') + ('-' if side == 1 else '+') + q('分', 'je', 'ad')
                ws[f'{c}{r}'].value = f'=IF($B{r}="",0,ROUND({f},2))'
            bk.name(f'往_{i}{"收" if side == 1 else "付"}{e}', f'_往来!${c}${T0}:${c}${last}')
    for r in range(T0, last):
        ws[f'A{r}'].value = r - 4; ws[f'B{r}'].value = f'=INDEX(单位表,$A{r})&""'
    ws[f'A{last}'].value, ws[f'B{last}'].value = 999, '（单位没登记）'
    bk.name('往_名', f'_往来!$B${T0}:$B${last}'); bk.name('往_序', f'_往来!$A${T0}:$A${last}')
    # 应收应付、发票跟进选的那一家：每个单位算一行，按余额（缺票）大小排
    X = {k: CL(24 + i) for i, k in enumerate('初 末 增 收 月增 月收 s30 s60 s90 a30 a60 a90 a99 键 - 票要 票有 票缺 票键'.split()) if k != '-'}
    for k, c in X.items():
        head(ws, f'{c}4', k)
    for r in range(T0, last + 1):
        x = {k: f'${c}{r}' for k, c in X.items()}
        K = f'(应_边*10^4+应_公司*10^3+$A{r})'
        on = lambda f, z=0, co='应_公司': f'=IF(OR($B{r}="",{co}=0),{z},{f})'
        S = lambda p, a, b, cd: f'SUMIFS({p}_{a},{p}_{b},{K},{cd.replace("#", p)})'
        inc = lambda cd, cb: f'IF(应_边=1,{S("销", "je", "ak", cd)}+{S("分", "je", "aj", cd)},{S("采", "je", "ak", cd)}+{S("销", "je", "bp", cd)}+{S("固", "hj", "ak", cb)}+{S("分", "je", "ad", cd)})'
        out = lambda cd: f'IF(应_边=1,-1,1)*-{S("资", "je", "ak", cd)}'.replace('IF(应_边=1,-1,1)*-', 'IF(应_边=1,1,-1)*') + f'+IF(应_边=1,{S("分", "je", "ad", cd)},{S("分", "je", "aj", cd)})'
        pick = lambda e: 'INDEX($C{0}:$V{0},(应_公司-1)*4+IF(应_边=1,0,2)+{1})'.format(r, e + 1)
        ys, ms = '#_p,">=2",#_p,"<=3"', '#_p,3'
        ws[f'{X["初"]}{r}'].value = on(pick(0)); ws[f'{X["末"]}{r}'].value = on(pick(1))
        ws[f'{X["增"]}{r}'].value = on(f'ROUND({inc(ys, "#_bp,{0}>=2{0},#_bp,{0}<=3{0}".format(chr(34)))},2)'); ws[f'{X["收"]}{r}'].value = on(f'ROUND({x["初"]}+{x["增"]}-{x["末"]},2)')
        ws[f'{X["月增"]}{r}'].value = on(f'ROUND({inc(ms, "#_bp,3")},2)'); ws[f'{X["月收"]}{r}'].value = on(f'ROUND({out(ms)},2)')
        for k, d in (('s30', 30), ('s60', 60), ('s90', 90)):
            cd = f'#_p,"<=3",#_rq,">"&(月末-{d})'
            ws[f'{X[k]}{r}'].value = on(f'IF({x["末"]}<=0,0,IF(应_边=1,{S("销", "je", "ak", cd)},{S("采", "je", "ak", cd)}+{S("销", "je", "bp", cd)}+{S("固", "hj", "ak", cd.replace("#_p", "#_bp"))}))')
        ws[f'{X["a30"]}{r}'].value = f'=ROUND(MAX(0,MIN({x["末"]},{x["s30"]})),2)'
        ws[f'{X["a60"]}{r}'].value = f'=ROUND(MAX(0,MIN({x["末"]},{x["s60"]})-{x["a30"]}),2)'; ws[f'{X["a90"]}{r}'].value = f'=ROUND(MAX(0,MIN({x["末"]},{x["s90"]})-{x["a30"]}-{x["a60"]}),2)'
        ws[f'{X["a99"]}{r}'].value = f'=ROUND(MAX(0,{x["末"]})-{x["a30"]}-{x["a60"]}-{x["a90"]},2)'
        ws[f'{X["键"]}{r}'].value = f'=IF(AND({x["初"]}=0,{x["末"]}=0,{x["增"]}=0,{x["收"]}=0),"",{x["末"]}-(ROW()-4)/10^6)'
        KP = f'(票_公司*10^3+$A{r})'         # 票_边 1 销售、2 采购；期初没开＝边 1、没到＝边 2
        ws[f'{X["票要"]}{r}'].value = on(f'ROUND(SUMIF(期_pk,票_边*10^4+{KP},期_mp)+IF(票_边=1,SUMIF(销_fk,{KP},销_je),SUMIF(采_fk,{KP},采_je)+SUMIF(销_bf,{KP},销_je)),2)', co='票_公司')
        ws[f'{X["票有"]}{r}'].value = on(f'ROUND(IF(票_边=1,SUMIF(出_fk,{KP},出_je),SUMIF(进_fk,{KP},进_je)),2)', co='票_公司')
        ws[f'{X["票缺"]}{r}'].value = f'=ROUND({x["票要"]}-{x["票有"]},2)'; ws[f'{X["票键"]}{r}'].value = f'=IF(AND({x["票要"]}=0,{x["票有"]}=0),"",{x["票缺"]}-(ROW()-4)/10^6)'
    for k, c in X.items():
        bk.name(f'看_{k}', f'_往来!${c}${T0}:${c}${last}')
    wp = bk.hidden('_票', '每个单位还缺多少票（含税）：前五栏＝我们还没开给客户，后五栏＝供应商还没开给我们；负数＝票多了')
    for s, side in ((0, 1), (5, 2)):
        for i in FR:
            c = CL(1 + s + i); head(wp, f'{c}4', ('没开' if side == 1 else '没到') + str(i))
            for r in range(T0, last + 1):
                k = f'({i * 1000}+_往来!$A{r})'
                need = f'SUMIF(销_fk,{k},销_je)-SUMIF(出_fk,{k},出_je)' if side == 1 else f'SUMIF(采_fk,{k},采_je)+SUMIF(销_bf,{k},销_je)-SUMIF(进_fk,{k},进_je)'
                wp[f'{c}{r}'].value = f'=IF(_往来!$B{r}="",0,ROUND(SUMIF(期_pk,{side * 10000}+{k},期_mp)+{need},2))'
            bk.name(f'缺_{i}{"开" if side == 1 else "到"}', f'_票!${c}${T0}:${c}${last}')


# ---------- 科目 ----------
LEAF = [('in', '内销收入'), ('ex', '出口收入'), ('k12', '其他业务收入'), ('cs', '销售成本'), ('cu', '领用耗用'), ('k15', '加工费用'), ('k19', '税金及附加'), ('k16', '销售费用'), ('k17', '管理费用'), ('k18', '财务费用'), ('k13', '其他收益'), ('k14', '营业外收入'), ('k20', '营业外支出'), ('k21', '所得税费用')]
BAL = [('cash', '货币资金'), ('kc', '存货'), ('kw', '存货（集团成本）'), ('fa', '固定资产原价'), ('dep', '累计折旧')] + [(f'k{c}', KM[c - 1]) for c in range(3, 12)]
INC = {'in', 'ex', 'k12', 'k13', 'k14'}


def leaf(k, co, cond, dep, zp):
    """一个损益项目的公式（正数＝收入或费用）。cond(前缀)＝期间条件；dep(键)＝折旧；zp＝处置条件"""
    if k in ('in', 'ex'):
        return f'SUMIFS(销_sr,销_ck,{co}*10+{1 if k == "in" else 2},{cond("销")})'
    if k in ('cs', 'cu'):
        return f'SUMIFS(库_cv,库_ck,{co}*10+{1 if k == "cs" else 2},{cond("库")})'
    n = int(k[1:]); s = 1 if k in INC else -1; key = f'{co}*100+{n}'
    f = f'{"" if s > 0 else "-"}SUMIFS(资_je,资_gk,{key},{cond("资")}){"+" if s > 0 else "-"}SUMIFS(分_je,分_dk,{key},{cond("分")}){"-" if s > 0 else "+"}SUMIFS(分_je,分_jk,{key},{cond("分")})'
    if n in (15, 16, 17):
        f += f'+SUMIFS(薪_zc,薪_gk,{key},{cond("薪")})+{dep(key)}'
    if n == 15:
        f += f'+SUMIFS(采_cb,采_fy,{co},{cond("采")})+SUMIFS(销_je,销_nb,{co},销_kc,0,{cond("销")})-SUMIFS(销_bk,销_nb,{co},销_kc,0,{cond("销")})-SUMIFS(加_fc,加_co,{co},{cond("加")})'
    if n == 20:
        f += f'+SUMIFS(固_yv,固_co,{co},{zp})-SUMIFS(固_zc,固_co,{co},{zp})'
    return f


def elim(k, cond):
    """内部抵销：把五家合计里内部的那部分减掉"""
    if k in ('in', 'ex'):
        return '-(' + '+'.join(f'SUMIFS(销_sr,销_ck,{i}*10+{1 if k == "in" else 2},销_nb,">0",{cond("销")})' for i in FR) + ')'
    if k in ('cs', 'cu'):
        return '+'.join(f'SUMIFS(库_cw,库_ck,{i}*10+{1 if k == "cs" else 2},{cond("库")})-SUMIFS(库_cv,库_ck,{i}*10+{1 if k == "cs" else 2},{cond("库")})' for i in FR)
    n = int(k[1:]); s = '-' if k in INC else '+'; z = '+' if k in INC else '-'
    f = s + '(' + '+'.join(f'SUMIFS(资_je,资_gk,{i}*100+{n},资_nb,1,{cond("资")})+SUMIFS(分_je,分_dk,{i}*100+{n},分_nb,1,{cond("分")})' for i in FR) + ')' + z + '(' + '+'.join(f'SUMIFS(分_je,分_jk,{i}*100+{n},分_nb,1,{cond("分")})' for i in FR) + ')'
    return f + (f'-SUMIFS(销_sr,销_nb,">0",销_kc,0,{cond("销")})' if n == 15 else '')


PL = [('一、营业收入', ['+in', '+ex', '+k12'], 1), ('　内销收入', 'in', 0), ('　出口收入', 'ex', 0), ('　其他业务收入', 'k12', 0), ('减：营业成本', ['+cs', '+cu', '+k15'], 1), ('　销售成本', 'cs', 0), ('　领用耗用（食材、盘亏）', 'cu', 0), ('　加工费用（人工、水电、折旧等）', 'k15', 0),
      ('　　毛利', ['+in', '+ex', '+k12', '-cs', '-cu', '-k15'], 2), ('减：税金及附加', 'k19', 0), ('　　销售费用', 'k16', 0), ('　　管理费用', 'k17', 0), ('　　财务费用', 'k18', 0), ('加：其他收益（政府补贴）', 'k13', 0),
      ('二、营业利润', ['+in', '+ex', '+k12', '-cs', '-cu', '-k15', '-k19', '-k16', '-k17', '-k18', '+k13'], 1), ('加：营业外收入', 'k14', 0), ('减：营业外支出', 'k20', 0),
      ('三、利润总额', ['+in', '+ex', '+k12', '-cs', '-cu', '-k15', '-k19', '-k16', '-k17', '-k18', '+k13', '+k14', '-k20'], 1), ('减：所得税费用', 'k21', 0), ('四、净利润', ['+in', '+ex', '+k12', '-cs', '-cu', '-k15', '-k19', '-k16', '-k17', '-k18', '+k13', '+k14', '-k20', '-k21'], 1)]
MEAS = ['今年以前', '本年到上月', '本月', '本年累计']


def pl_rows(ws, r0, cols, base_row):
    """由明细行（base_row[键]）拼成利润表的行"""
    for i, (t, d, _) in enumerate(PL):
        ws[f'A{r0 + i}'].value = t
        for c in cols:
            ws[f'{c}{r0 + i}'].value = f'={c}{base_row[d]}' if isinstance(d, str) else '=ROUND(' + ''.join(f'{x[0]}{c}{base_row[x[1:]]}' for x in d).lstrip('+') + ',2)'


def accounts(bk):
    # _科目：资产负债项目的变动。四段（期初、今年以前、本年到上月、本月）× 五家
    ws = bk.hidden('_科目', '资产负债项目：期初和每段期间的变动。负债、权益按贷方为正，资产按借方为正')
    row = {}
    for m, t in enumerate(['期初'] + MEAS[:3]):
        for i in FR:
            head(ws, (4, 2 + m * NC + i), f'{t}{i}')
    op = {'k3': '其他应收款', 'k4': '其他应付款', 'k5': '应付职工薪酬', 'k6': '应交税费', 'k7': '短期借款', 'k8': '长期借款', 'k9': '实收资本', 'k10': '长期待摊费用', 'fa': '固定资产原价', 'dep': '减：累计折旧'}
    for j, (k, t) in enumerate(BAL):
        r = row[k] = T0 + j; ws[f'A{r}'].value, ws[f'B{r}'].value = k, t
        for i in FR:
            c0 = CL(2 + i)
            ws[f'{c0}{r}'].value = {'cash': f'=ROUND(SUMIF(账户公司,{i},账户期初),2)', 'kc': f'=ROUND(SUMIFS(库_iv,库_co,{i},库_t,10),2)', 'kw': f'=ROUND(SUMIFS(库_iw,库_co,{i},库_t,10),2)'}.get(k) or (f'=取_期初!{CL(1 + i)}{QR[op[k]]}' if k in op else 0)
            for m in (1, 2, 3):
                c = CL(2 + m * NC + i); key = i * 100 + int(k[1:]) if k[0] == 'k' and k[1:].isdigit() else 0
                P_m = lambda p: f'{p}_p,{m}'
                if k == 'cash':
                    f = f'SUMIFS(资_je,资_co,{i},{P_m("资")})'
                elif k in ('kc', 'kw'):
                    a, b = ('iv', 'uv') if k == 'kc' else ('iw', 'uw')
                    f = f'SUMIFS(库_{a},库_co,{i},库_t,">10",{P_m("库")})-SUMIFS(库_{b},库_co,{i},库_t,">10",{P_m("库")})'
                elif k == 'fa':
                    f = f'SUMIFS(固_yv,固_co,{i},固_bp,{m})-SUMIFS(固_yv,固_co,{i},固_zp,{m})'
                elif k == 'dep':
                    a, b = {1: ('d0', 'yt'), 2: ('e', 'd0'), 3: ('d', 'e')}[m]
                    f = f'SUMIF(固_co,{i},固_{a})-SUMIF(固_co,{i},固_{b})-SUMIFS(固_zc,固_co,{i},固_zp,{m})'
                else:
                    f = f'SUMIFS(资_je,资_gk,{key},{P_m("资")})+SUMIFS(分_je,分_dk,{key},{P_m("分")})-SUMIFS(分_je,分_jk,{key},{P_m("分")})'
                    if k == 'k5':
                        f += f'+SUMIFS(薪_zc,薪_co,{i},{P_m("薪")})-SUMIFS(薪_ge,薪_co,{i},{P_m("薪")})'
                    if k == 'k6':
                        f += f'+SUMIFS(薪_ge,薪_co,{i},{P_m("薪")})+SUMIFS(销_se,销_co,{i},{P_m("销")})-SUMIFS(采_se,采_co,{i},{P_m("采")})-SUMIFS(销_bk,销_nb,{i},{P_m("销")})-SUMIFS(固_se,固_co,{i},固_bp,{m})'
                    if k in ('k3', 'k10'):
                        f = f'-({f})'
                ws[f'{c}{r}'].value = f'=ROUND({f},2)'
    # _利润：每个利润表项目 × 四段 ×（五家＋内部抵销）
    wp = bk.hidden('_利润', '利润表项目：今年以前、本年到上月、本月、本年累计；每段是五家公司，最后一栏是内部抵销')
    lr = {k: T0 + i for i, (k, _) in enumerate(LEAF)}; top = T0 + len(LEAF) + 1
    for m, t in enumerate(MEAS):
        for i in list(FR) + [6]:
            c = CL(1 + m * 6 + i); head(wp, f'{c}4', t + (str(i) if i < 6 else '抵销'))
            for k, name in LEAF:
                r = lr[k]; wp[f'A{r}'].value = name
                if m == 3:
                    wp[f'{c}{r}'].value = f'=ROUND({CL(7 + i)}{r}+{CL(13 + i)}{r},2)'; continue
                n = m + 1; cond = lambda p, n=n: f'{p}_p,{n}'
                a, b = {1: ('d0', 'yt'), 2: ('e', 'd0'), 3: ('d', 'e')}[n]
                dep = lambda key: f'SUMIF(固_gk,{key},固_{a})-SUMIF(固_gk,{key},固_{b})'
                wp[f'{c}{r}'].value = f'=ROUND({leaf(k, i, cond, dep, f"固_zp,{n}") if i < 6 else elim(k, cond)},2)'
    pl_rows(wp, top, [CL(c) for c in range(2, 26)], lr)
    PLR = {t: top + i for i, (t, *_) in enumerate(PL)}
    # _资负：年初 5 栏＋抵销，期末 5 栏＋抵销；下面是内部往来
    wb_ = bk.hidden('_资负', '资产负债表项目：年初（B～F，G 抵销）、期末（H～L，M 抵销）')
    AS = ['货币资金', '应收账款', '预付账款', '其他应收款', '存货', '其他流动资产（留抵税额）', '流动资产合计', '固定资产原价', '减：累计折旧', '固定资产净值', '长期待摊费用', '非流动资产合计', '资产总计']
    LS_ = ['短期借款', '应付账款', '预收账款', '应付职工薪酬', '应交税费', '其他应付款', '流动负债合计', '长期借款', '负债合计', '实收资本', '未分配利润', '所有者权益合计', '负债和所有者权益总计']
    R = {t: T0 + i for i, t in enumerate(AS + LS_)}
    nr = T0 + len(R) + 2                                      # 内部往来：行＝谁，栏＝对谁（正数＝对方欠我）
    for e, c0 in ((0, 1), (1, 7)):
        for i in FR:
            c = CL(c0 + i); head(wb_, f'{c}4', ('期末' if e else '年初') + str(i))
            for j in FR:
                wb_.cell(nr + j - 1, c0 + i).value = f'=ROUND(-SUMIFS(资_je,资_nk,{j * 10 + i},资_p,{chr(34) + "<=3" + chr(34) if e else 1}),2)'
        head(wb_, f'{CL(c0 + 6)}4', '抵销')
        for i in list(FR) + [6]:
            c = CL(c0 + i)
            bal = lambda k: '+'.join(f'_科目!{CL(2 + m * NC + i)}{row[k]}' for m in range(4 if e else 2))
            peer = f'{CL(c0 + 1)}{nr + i - 1}:{CL(c0 + 5)}{nr + i - 1}'
            if i < 6:
                F = {'货币资金': bal('cash'), '应收账款': f'SUMIF(往_{i}收{e},">0")', '预付账款': f'-SUMIF(往_{i}付{e},"<0")', '其他应收款': f'MAX(0,{bal("k3")})+MAX(0,-({bal("k4")}))+SUMIF({peer},">0")', '存货': bal('kc'), '其他流动资产（留抵税额）': f'MAX(0,-({bal("k6")}))', '固定资产原价': bal('fa'), '减：累计折旧': bal('dep'), '长期待摊费用': bal('k10'),
                     '短期借款': bal('k7'), '应付账款': f'SUMIF(往_{i}付{e},">0")', '预收账款': f'-SUMIF(往_{i}收{e},"<0")', '应付职工薪酬': bal('k5'), '应交税费': f'MAX(0,{bal("k6")})', '其他应付款': f'MAX(0,{bal("k4")})+MAX(0,-({bal("k3")}))-SUMIF({peer},"<0")', '长期借款': bal('k8'), '实收资本': bal('k9'),
                     '未分配利润': f'取_期初!{CL(1 + i)}{QR["未分配利润"]}+_利润!{CL(1 + i)}{PLR["四、净利润"]}+{bal("k11")}' + (f'+_利润!{CL(19 + i)}{PLR["四、净利润"]}' if e else '')}
            else:                                             # 内部抵销：前 5 个往来单位就是五家公司
                hd = lambda s, sign: '+'.join(f'SUMIF(_往来!${wl(x, s, e)}${T0}:${wl(x, s, e)}${T0 + NC - 1},"{sign}0")' for x in FR)
                box = f'{CL(c0 + 1)}{nr}:{CL(c0 + 5)}{nr + 4}'; own = '+'.join(f'MAX(0,{{s}}{CL(c0 + x)}{nr + x - 1})' for x in FR)
                kc = '+'.join(f'_科目!{CL(2 + m * NC + x)}{{}}' for x in FR for m in range(4 if e else 2))
                F = {'应收账款': f'-({hd("收", ">")})', '预付账款': hd('付', '<'), '其他应收款': f'-SUMIF({box},">0")+{own.format(s="")}', '存货': f'({kc.format(*[row["kw"]] * 99)})-({kc.format(*[row["kc"]] * 99)})', '应付账款': f'-({hd("付", ">")})', '预收账款': hd('收', '<'), '其他应付款': f'SUMIF({box},"<0")+{own.format(s="-")}'}
                F['未分配利润'] = F['存货']
            F['流动资产合计'] = f'SUM({c}{R["货币资金"]}:{c}{R["流动资产合计"] - 1})'; F['固定资产净值'] = f'{c}{R["固定资产原价"]}-{c}{R["减：累计折旧"]}'; F['非流动资产合计'] = f'{c}{R["固定资产净值"]}+{c}{R["长期待摊费用"]}'; F['资产总计'] = f'{c}{R["流动资产合计"]}+{c}{R["非流动资产合计"]}'
            F['流动负债合计'] = f'SUM({c}{R["短期借款"]}:{c}{R["流动负债合计"] - 1})'; F['负债合计'] = f'{c}{R["流动负债合计"]}+{c}{R["长期借款"]}'; F['所有者权益合计'] = f'{c}{R["实收资本"]}+{c}{R["未分配利润"]}'; F['负债和所有者权益总计'] = f'{c}{R["负债合计"]}+{c}{R["所有者权益合计"]}'
            for t, r in R.items():
                wb_[f'A{r}'].value = t; wb_[f'{c}{r}'].value = f'=ROUND({F.get(t, "0")},2)'
    for j in FR:
        wb_[f'A{nr + j - 1}'].value = f'内部往来 {j} 对'
        wb_[f'A{nr + 6 + j}'].value = f'{j} 的应收－对方的应付'
        for i in FR:
            wb_[f'{CL(7 + i)}{nr + 6 + j}'].value = '=0' if i == j else f'=ROUND(_往来!${wl(j, "收", 1)}${T0 + i - 1}-_往来!${wl(i, "付", 1)}${T0 + j - 1},2)'
    return dict(bs=R, assets=AS, liab=LS_, nr=nr, pl=PLR, leaf=lr, gl=row)


def build_core(bk, caps=None):
    caps = {**CAP, '库': N_KC, **(caps or {})}
    bases(bk); mirrors(bk, caps); stock(bk, caps['库']); parties(bk)
    bk.at = accounts(bk)
