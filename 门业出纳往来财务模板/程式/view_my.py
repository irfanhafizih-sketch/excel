"""报表本看得见的新表：首页、账户明细、应收应付汇总／明细、对账单、经营汇总、报表说明。"""
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font
from openpyxl.utils import column_index_from_string as CI
from core_my import NGY, NKH
from lay_my import *
from sty import *

N_HZ = {1: 500, 2: 200}                                    # 汇总列几行
N_MX = {1: 800, 2: 800}                                    # 明细列几行
N_DZ, N_ZH = 600, 600                                      # 对账单、账户明细
GRN = '30561E'
RED = Font(color='FFC00000', bold=True)


def lab(ws, a, t, bg=SUB):
    put(ws, a, t, h='center', bold=True, bg=bg)


def pick(ws, a, src=None, fmt=None, v=None):
    c = put(ws, a, v, fmt, 'center', True, IN, 'C00000', size=11)
    if src:
        dv(ws, a, src)
    return c


def total(ws, a, v, fmt=MON, h='right'):
    return put(ws, a, v, fmt, h, True, SUB, 'C00000')


# ---------- 账户明细（代替原来一个账户一张的子表；复制这张表、改 B2 就是另一个账户） ----------
def account(bk):
    ws = sheet(bk.wb, '账户明细', None, None, [11, 14, 16, 30, 13, 14, 14, 15, 20, 20, 13, 20], '806000')
    ws['A1'].value = '=IF($B$2="","账户流水明细","【"&$B$2&"】账户流水明细")'
    n = N_ZH
    lab(ws, 'A2', '账户'); pick(ws, 'B2', '选账户', v='=INDEX(账户表,1)')
    for i in range(1, 13):
        ws.cell(2, i).fill = NOTE
    ws['B2'].fill = IN
    lab(ws, 'C2', '年份（空＝全部）→'); pick(ws, 'D2'); lab(ws, 'E2', '月份 →'); pick(ws, 'F2', '"1,2,3,4,5,6,7,8,9,10,11,12"')
    put(ws, 'G2', f'=IF($P$3=0,"※ 账户名称不对",IF($P$5>{n},"※ 有 "&$P$5&" 笔，这里只列前 {n} 笔，请选年份、月份",IF(AND($D$2="",$F$2<>""),"※ 选了月份，年份也要填","想每个账户一张：复制这张表，改 B2 就行。")))', size=9, color='8B5E00', box=False)
    ws['O1'].value, ws['P1'].value = '看法 1 全部 2 一年 3 一个月', '=IF(N($D$2)<2000,1,IF(AND(N($F$2)>=1,N($F$2)<=12),3,2))'
    ws['O2'].value, ws['P2'].value = '找什么', '=IF($P$1=1,$P$3,IF($P$1=2,$P$3*10^4+$D$2,$P$3*10^6+$D$2*100+$F$2))'
    ws['O3'].value, ws['P3'].value = '账户序', '=IF($B$2="",0,IFERROR(MATCH($B$2,账户表,0),0))'
    ws['O4'].value, ws['P4'].value = '取数行', '=MAX(1,取_流水!$B$1)'
    ws['O5'].value, ws['P5'].value = '笔数', '=IF($P$3=0,0,IF($P$1=1,COUNTIF(流_zx,$P$2),IF($P$1=2,COUNTIF(流_zn,$P$2),COUNTIF(流_zm,$P$2))))'
    ws['O6'].value, ws['P6'].value = '从哪个月起', '=IF($P$1=1,0,IF($P$1=2,$D$2*100+1,$D$2*100+$F$2))'
    ws['O7'].value, ws['P7'].value = '到哪个月', '=IF($P$1=1,999999,IF($P$1=2,$D$2*100+12,$D$2*100+$F$2))'
    s = lambda k, sx: f'SUMIFS(流_{k},流_zx,$P$3,流_yf,">="&$P$6,流_yf,"<="&$P$7,流水属性,"{sx}")'
    for a, t, f in (('A3', '期初余额', '=IF($P$3=0,0,ROUND(INDEX(账户期初,$P$3)+IF($P$1=1,0,SUMIFS(流_sr,流_zx,$P$3,流_yf,"<"&$P$6)-SUMIFS(流_zc,流_zx,$P$3,流_yf,"<"&$P$6)),2))'), ('C3', '收入 / 支出', None), ('F3', '内部转入 / 转出', None), ('I3', '期末余额', '=ROUND($B$3+$D$3-$E$3+$G$3-$H$3,2)')):
        lab(ws, a, t)
        if f:
            total(ws, ('B3' if a == 'A3' else 'J3'), f)
    total(ws, 'D3', f'=ROUND({s("sr", "<>内部转账")},2)'); total(ws, 'E3', f'=ROUND({s("zc", "<>内部转账")},2)'); total(ws, 'G3', f'=ROUND({s("sr", "内部转账")},2)'); total(ws, 'H3', f'=ROUND({s("zc", "内部转账")},2)')
    for i, t in enumerate(['序号', '日期', '收/支类别', '摘要内容', '单号', '收入', '支出', '账户余额', '客户', '供应商 / 其他单位', '对方账户', '备注'], 1):
        head(ws, (4, i), t, GOLD)
    ws.row_dimensions[4].height = 26
    st = Stamp(ws)
    m = lambda f: f'IF($P$1=1,{f("zx")},IF($P$1=2,{f("zn")},{f("zm")}))'
    for k in range(n):
        r = 5 + k
        ws[f'N{r}'].value = (f'=IF($P$3=0,0,IFERROR({m(lambda q: f"MATCH($P$2,流_{q},0)")},0))' if k == 0 else
                             f'=IF(OR(N{r - 1}=0,N{r - 1}>=$P$4),0,IFERROR(N{r - 1}+{m(lambda q: f"MATCH($P$2,INDEX(流_{q},N{r - 1}+1):INDEX(流_{q},$P$4),0)")},0))')
        x = f'$N{r}'
        I = lambda q: f'INDEX(流_{q},{x})'
        V = [(str(k + 1), '0', 'center'), (I('rq'), DAY, 'center'), (I('lb'), None, 'center'), (I('zy'), None, 'left'), (I('dh'), None, 'center'), (I('sr'), MON, 'right'), (I('zc'), MON, 'right'), (f'ROUND($B$3+SUM($F$5:$F{r})-SUM($G$5:$G{r}),2)', MON, 'right'),
             (I('kh'), None, 'left'), (f'IF({I("gy")}="",{I("qt")},{I("gy")})', None, 'left'), (I('df'), None, 'center'), (I('bz'), None, 'left')]
        for i, (f, fm, h) in enumerate(V, 1):
            st(r, i, f'=IF({x}=0,"",{f})', i, fmt=fm, h=h, box=False, bold=i == 8)
    grid(ws, f'A5:L{4 + n}', '$A5'); marks(ws, 'G2'); hide(ws, 'M', 'N', 'O', 'P')
    ws.freeze_panes = 'A5'; ws.print_title_rows = '1:4'


# ---------- 应收 / 应付 汇总 ----------
def party(bk, side):
    t, who, q, act, out, n = ('应收汇总', '客户', '客', '收款', '出货', N_HZ[1]) if side == 1 else ('应付汇总', '供应商', '供', '付款', '入库', N_HZ[2])
    ct = f'IF(收付月,"","")'
    H = [('序', 6, None), (who, 28, '名'), ('业务员', 9, '业')] if side == 1 else [('序', 6, None), (who, 28, '名')]
    H += [('月初余额', 15, '期+出0-收0'), (f'本月{out}', 15, '出-出0'), (f'本月{act}', 15, '收-收0'), ('月末余额', 16, '余'), (f'没{act[0]}的货款', 16, '没'), ('预收 / 订金' if side == 1 else '预付', 15, '预'),
          ('30 天以内', 14, 'a1'), ('31–60 天', 14, 'a2'), ('61–90 天', 14, 'a3'), ('90 天以上', 14, 'a4'), ('期初欠款\n还没清', 14, '没-a1-a2-a3-a4'), (f'本年{out}', 16, '出年'), (f'本年{act}', 16, '收年'), (f'最近{out}', 12, '末出'), (f'最近{act}', 12, '末收')]
    ws = sheet(bk.wb, t, f'="{t} · "&管理年度&" 年 "&看月&" 月"', '="算到 "&TEXT(截止日,"yyyy/mm/dd")&"。按月末余额从大到小排。月末余额 ＝ 没%s的货款 － %s；天数从%s那天起算。看哪个月在首页改。"' % (act[0], '预收' if side == 1 else '预付', out), [h[1] for h in H], '375623' if side == 1 else '833C0B')
    cnt = f'COUNTIF({q}_显,1)'
    put(ws, 'A3', f'="共 "&{cnt}&" 家"&IF({cnt}>{n},"，这里只列前 {n} 家（合计是全部的）","")&IF({q}_放不下>0,"　※ 没登记的{who}太多，有 "&{q}_放不下&" 家没算进来，请登记到【基础资料】","")', size=9, color='8B5E00', box=False)
    bg = GREEN if side == 1 else GOLD
    hid = CL(len(H) + 2)
    first = 4 if side == 1 else 3
    for i, (h, w, f) in enumerate(H, 1):
        head(ws, (5, i), h, bg)
        if i < first:
            total(ws, (4, i), '合计' if i == 2 else None, h='center')
        elif f in ('末出', '末收'):
            total(ws, (4, i), None)
        else:
            total(ws, (4, i), '=ROUND(' + ''.join(('' if j == 0 else x[0]) + f'SUM({q}_{x[1] if j else x})' for j, x in enumerate(split(f))) + ',2)')
    ws.row_dimensions[5].height = 32
    st = Stamp(ws)
    for k in range(n):
        r = 6 + k
        ws[f'{hid}{r}'].value = f'=IF({k + 1}>{cnt},0,MATCH({k + 1},{q}_次,0))'
        x = f'${hid}{r}'
        for i, (h, w, f) in enumerate(H, 1):
            v = str(k + 1) if i == 1 else ('ROUND(' if i >= first and f not in ('末出', '末收') else '') + ''.join(('' if j == 0 else y[0]) + f'INDEX({q}_{y[1] if j else y},{x})' for j, y in enumerate(split(f))) + (',2)' if i >= first and f not in ('末出', '末收') else '')
            st(r, i, f'=IF({x}=0,"",{v})', i, fmt=None if i < first else (DAY if f in ('末出', '末收') else MON), h='center' if i in (1, 3) and i < first or f in ('末出', '末收') else ('left' if i < first else 'right'), box=False, bold=f == '余')
    last = CL(len(H))
    a = CL([h[2] for h in H].index('a3') + 1); b = CL([h[2] for h in H].index('a4') + 1)
    ws.conditional_formatting.add(f'{a}6:{b}{5 + n}', FormulaRule(formula=[f'AND(ISNUMBER({a}6),{a}6>0)'], font=Font(color='FFC00000')))
    grid(ws, f'A6:{last}{5 + n}', '$A6'); marks(ws, 'A3'); hide(ws, CL(len(H) + 1), hid)
    ws.auto_filter.ref = f'A5:{last}{5 + n}'; ws.freeze_panes = 'C6'; ws.print_title_rows = '1:5'


def split(f):
    """'期+出0-收0' → ['期', ('+','出0'), ('-','收0')]"""
    import re
    p = re.split(r'([+-])', f)
    return [p[0]] + [(p[i], p[i + 1]) for i in range(1, len(p), 2)]


# ---------- 应收明细（一单一行）、应付明细（一张送货单一行） ----------
def detail(bk, side):
    if side == 1:
        t, p, q, who = '应收明细', '销', '收单', '客户'
        H = [('序', 6), ('客户', 26), ('订单号', 14), ('送货单号', 14), ('业务员', 9), ('出货日期', 12), ('数量', 8), ('订单总金额', 14), ('应收金额', 15), ('已收', 15), ('没收', 15), ('过了几天', 9), ('状态', 14), ('备注', 28)]
        opts = '没收完的,全部出货,本月出货,没出货的订单,超期没收的'
        no = '应收按出货那天算。已收＝写了单号的收款对到这一单，加上没写单号、按先后冲到这一单的。还没出货的单，「已收」是收到的订金。期初欠款不在这里，看应收汇总。'
    else:
        t, p, q, who = '应付明细', '入', '付单', '供应商'
        H = [('序', 6), ('供应商', 24), ('送货单号', 18), ('类型', 11), ('回货日期', 12), ('行数', 7), ('算出来的金额', 14), ('应付金额', 15), ('差异', 10), ('已付', 15), ('没付', 15), ('过了几天', 9), ('状态', 14), ('材质 / 备注', 32)]
        opts = '没付完的,全部入库,本月入库,没回货的,超期没付的'
        no = '同一家供应商同一张送货单合成一行（没写送货单号的一行算一张）。应付按送货单金额，没填就按算出来的金额。写了送货单号的付款直接冲那张单，其他的从最早的开始冲。'
    ws = sheet(bk.wb, t, f'="{t} · 算到 "&TEXT(截止日,"yyyy/mm/dd")', no, [h[1] for h in H], '375623' if side == 1 else '833C0B')
    n = N_MX[side]
    lab(ws, 'A3', '看'); pick(ws, 'B3', f'"{opts}"', v=opts.split(',')[0])
    lab(ws, 'C3', f'{who}名里有 →'); pick(ws, 'D3'); put(ws, 'E3', '空着＝全部', size=9, color='8B5E00', box=False)
    ws['Q3'].value = f'=IFERROR(MATCH($B$3,{{"' + opts.replace(',', '","') + '"},0),1)'; ws['R3'].value = '=TRIM($D$3&"")'
    bk.name(f'{q}_范', f'{t}!$Q$3'); bk.name(f'{q}_名', f'{t}!$R$3')
    cnt = f'MAX({p}_qn)'
    put(ws, 'L3', f'="共 "&{cnt}&" 行"&IF({cnt}>{n},"，※ 只列前 {n} 行，请选{who}","")', size=9, color='8B5E00', box=False)
    lab(ws, 'G3', '合计')
    if side == 1:
        for a, f in (('H3', 'zj'), ('I3', 'am'), ('K3', 'rm')):
            total(ws, a, f'=ROUND(SUMIF(销_qf,1,销_{f}),2)')
        total(ws, 'J3', '=ROUND(IF(收单_范=4,SUMIFS(销_gd,销_qf,1,销_dt,1),SUMIF(销_qf,1,销_ok)-K3),2)')
    else:
        total(ws, 'H3', '=ROUND(IF(付单_范=4,0,SUMIF(入_qf,1,入_go)),2)'); total(ws, 'K3', '=ROUND(SUMIF(入_qf,1,入_gr),2)'); total(ws, 'J3', '=ROUND(H3-K3,2)')
    for i, (h, w) in enumerate(H, 1):
        head(ws, (4, i), h, GREEN if side == 1 else GOLD)
    ws.row_dimensions[3].height, ws.row_dimensions[4].height = 22, 26
    st = Stamp(ws)
    for k in range(n):
        r = 5 + k
        x = f'$P{r}'
        ws[f'P{r}'].value = f'=IF({k + 1}>{cnt},0,MATCH({k + 1},{p}_qn,0))'
        I = lambda c: f'INDEX({p}_{c},{x})'
        if side == 1:
            V = [(str(k + 1), '0', 'center'), (I('kh'), None, 'left'), (I('dd'), None, 'center'), (I('sh'), None, 'center'), (I('yw'), None, 'center'), (I('rq'), DAY, 'center'), (I('sl'), QTY, 'center'), (I('zj'), MON, 'right'), (I('am'), MON, 'right'),
                 (f'IF({I("wc")}=1,IF({I("dt")}=1,{I("gd")},0),ROUND({I("ok")}-{I("rm")},2))', MON, 'right'), (I('rm'), MON, 'right'), (f'IF({I("rm")}>0,截止日-{I("rq")},"")', '0', 'center'),
                 (f'IF({I("wc")}=1,IF(AND({I("dt")}=1,{I("gd")}>0),"没出货·有订金","没出货"),IF({I("ok")}<0,"退货冲减",IF({I("rm")}=0,"收清",IF({I("rm")}<{I("ok")},"收了一部分","没收"))))', None, 'center'), (I('bz'), None, 'left')]
        else:
            g = f'IF({I("g")}=0,{{a}},{{b}})'
            sm = lambda c: f'SUMIFS(入_{c},入_g,{I("g")},入_ok,"<>0")'
            je = g.format(a=I('je'), b=sm('je'))
            V = [(str(k + 1), '0', 'center'), (I('kh'), None, 'left'), (I('sh'), None, 'center'), (I('lx'), None, 'center'), (I('rq'), DAY, 'center'), (g.format(a='1', b=f'COUNTIF(入_g,{I("g")})'), '0', 'center'), (f'IF({I("go")}=0,0,ROUND({je},2))', MON, 'right'), (I('go'), MON, 'right'),
                 (f'IF({I("go")}=0,0,ROUND(H{r}-G{r},2))', MON, 'right'), (f'ROUND({I("go")}-{I("gr")},2)', MON, 'right'), (I('gr'), MON, 'right'), (f'IF({I("gr")}>0,截止日-{I("rq")},"")', '0', 'center'),
                 (f'IF({I("gw")}>0,IF({I("go")}=0,"没回货","一部分没回"),IF({I("go")}<0,"退货冲减",IF({I("gr")}=0,"付清",IF({I("gr")}<{I("go")},"付了一部分","没付"))))', None, 'center'), (f'{I("cz")}&IF({I("bz")}="",""," "&{I("bz")})', None, 'left')]
        for i, (f, fm, h) in enumerate(V, 1):
            st(r, i, f'=IF({x}=0,"",{f})', i, fmt=fm, h=h, box=False, bold=i == 11)
    grid(ws, f'A5:N{4 + n}', '$A5'); marks(ws, 'L3')
    ws.conditional_formatting.add(f'L5:L{4 + n}', FormulaRule(formula=['AND(ISNUMBER(L5),L5>提醒天数)'], font=RED))
    hide(ws, 'O', 'P', 'Q', 'R'); ws.auto_filter.ref = f'A4:N{4 + n}'; ws.freeze_panes = 'C5'; ws.print_title_rows = '1:4'


# ---------- 对账单 ----------
def statement(bk):
    ws = sheet(bk.wb, '对账单', '=IF($P$1=2,"供应商对账单","客户对账单")&IF($B$4="",""," · "&$B$4)', '选客户还是供应商，选名称和起止日期（黄格）。日期空着＝往来启用日期到首页那个月。可以直接打印给对方核对。', [6, 13, 9, 25, 34, 10, 11, 15, 15, 16, 22], '7030A0')
    lab(ws, 'A3', '对谁'); pick(ws, 'B3', '"客户,供应商"', v='客户'); lab(ws, 'A4', '名称'); pick(ws, 'B4', '对_名单'); ws.merge_cells('B4:D4')
    for a in ('C4', 'D4'):
        ws[a].border = BOX; ws[a].fill = IN
    lab(ws, 'E3', '开始日期 →'); pick(ws, 'F3', fmt=DAYIN); ws.merge_cells('F3:G3'); lab(ws, 'E4', '结束日期 →'); pick(ws, 'F4', fmt=DAYIN); ws.merge_cells('F4:G4')
    ws['O1'].value, ws['P1'].value = '2＝供应商', '=IF($B$3="供应商",2,1)'
    ws['O2'].value, ws['P2'].value = '客户序', '=IF(OR($P$1=2,$B$4=""),0,IFERROR(MATCH(TRIM($B$4),客_名,0),0))'
    ws['O3'].value, ws['P3'].value = '供应商序', '=IF(OR($P$1=1,$B$4=""),0,IFERROR(MATCH(TRIM($B$4),供_名,0),0))'
    ws['O4'].value, ws['P4'].value = '起', '=MAX(启用日,N($F$3))'; ws['O5'].value, ws['P5'].value = '止', '=IF(N($F$4)>0,INT($F$4),截止日)'
    for n, a in (('对_类', 1), ('对_客序', 2), ('对_供序', 3), ('对_起', 4), ('对_止', 5)):
        bk.name(n, f'对账单!$P${a}')
    cn = lambda s: f'MAX(1,IFERROR(LOOKUP(1,0/({s}_名<>""),{s}_行),1))'
    bk.name('对_名单', 'IF(对账单!$P$1=2,' + ','.join(f"{sh}!$B$5:INDEX({sh}!$B$5:$B${4 + k},对账单!$P${r})" for sh, k, r in (('_供应商', NGY, 7), ('_客户', NKH, 6))) + ')')
    ws['O6'].value, ws['P6'].value = '客户名单几行', f'=MAX(1,IFERROR(LOOKUP(1,0/(客_名<>""),ROW(客_名))-4,1))'; ws['O7'].value, ws['P7'].value = '供应商名单几行', f'=MAX(1,IFERROR(LOOKUP(1,0/(供_名<>""),ROW(供_名))-4,1))'
    end = 6 + N_DZ
    lab(ws, 'H3', '=IF($P$1=2,"本期入库","本期出货")'); total(ws, 'I3', f'=SUM(H7:H{end})'); lab(ws, 'H4', '=IF($P$1=2,"本期付款","本期收款")'); total(ws, 'I4', f'=SUM(I7:I{end})')
    lab(ws, 'J3', '=IF($P$1=2,"期末应付","期末应收")'); total(ws, 'J4', '=ROUND(N(J6)+I3-I4,2)')
    put(ws, 'K3', f'=IF($B$4="","← 先选名称",IF($P$2+$P$3=0,"※ 没有这个名称",IF($P$8>{N_DZ},"※ 有 "&$P$8&" 行，只列前 {N_DZ} 行，请缩短日期","")))', size=9, color='8B5E00', box=False); marks(ws, 'K3')
    for i, t in enumerate(['序', '日期', '类别', '单号', '摘要 / 品名规格', '数量', '单价', '=IF($P$1=2,"应付增加","应收增加")', '=IF($P$1=2,"付款","收款")', '余额', '备注'], 1):
        head(ws, (5, i), t, PURPLE)
    ws.row_dimensions[5].height = 26
    k0 = '对_起*10^7'
    a, b = f'SUMIFS(销_am,销_dz,">0",销_dz,"<"&{k0})', f'SUMIFS(入_am,入_dz,">0",入_dz,"<"&{k0})'
    fl = f'(SUMIFS(流_sr,流_dz,">0",流_dz,"<"&{k0})-SUMIFS(流_zc,流_dz,">0",流_dz,"<"&{k0}))'
    for i in range(1, 12):
        put(ws, (6, i), None, bg=AUTO)
    put(ws, 'B6', '=对_起', DAY, 'center', bg=AUTO); put(ws, 'E6', '期初余额', bold=True, bg=AUTO)
    put(ws, 'J6', f'=IF($P$1=2,IF($P$3=0,0,ROUND(INDEX(供_期,$P$3)+{b}+{fl},2)),IF($P$2=0,0,ROUND(INDEX(客_期,$P$2)+{a}-{fl},2)))', MON, 'right', True, AUTO)
    ws['O8'].value, ws['P8'].value = '行数', f'=COUNTIF(销_dz,">="&{k0})+COUNTIF(入_dz,">="&{k0})+COUNTIF(流_dz,">="&{k0})'
    st = Stamp(ws)
    for k in range(N_DZ):
        r = 7 + k
        pv = f'({k0}-0.5)' if k == 0 else f'$M{r - 1}'
        nx = lambda s: f'IF(COUNTIF({s}_dz,">"&{pv})=0,9E+15,_xlfn.MINIFS({s}_dz,{s}_dz,">"&{pv}))'
        ws[f'M{r}'].value = f'=IF({k + 1}>$P$8,0,MIN(IF($P$1=2,{nx("入")},{nx("销")}),{nx("流")}))'
        ws[f'N{r}'].value = f'=IF($M{r}=0,0,MOD($M{r},10^6))'
        x, ty = f'$N{r}', f'INT(MOD($M{r},10^7)/10^6)'
        I = lambda s, c: f'INDEX({s}_{c},{x})'
        gg = f'TRIM({I("入", "lx")}&" "&{I("入", "cz")}&" "&{I("入", "gg")}&IF({I("入", "wk")}*{I("入", "ch")}=0,""," "&{I("入", "wk")}&"×"&{I("入", "ch")}))'
        D = lambda f_goods_x, f_goods_r, f_flow: f'IF({ty}=1,IF($P$1=2,{f_goods_r},{f_goods_x}),{f_flow})'
        V = [(str(k + 1), '0', 'center'), (f'INT($M{r}/10^7)', DAY, 'center'), (D('"出货"', '"入库"', f'IF($P$1=2,IF({I("流", "zc")}>0,"付款","退回"),IF({I("流", "sr")}>0,"收款","退款"))'), None, 'center'),
             (D(f'{I("销", "dd")}&IF({I("销", "sh")}="",""," / "&{I("销", "sh")})', I('入', 'sh'), I('流', 'dh')), None, 'center'), (D('"门款"', gg, f'TRIM({I("流", "lb")}&" "&{I("流", "zy")}&IF({I("流", "ss")}=0,""," "&{I("流", "ss")}&"月份"))'), None, 'left'),
             (D(I('销', 'sl'), I('入', 'sl'), '""'), QTY, 'right'), (D('""', I('入', 'dj'), '""'), QTY, 'right'), (D(I('销', 'am'), I('入', 'am'), '0'), MON, 'right'), (D('0', '0', f'IF($P$1=2,-1,1)*({I("流", "sr")}-{I("流", "zc")})'), MON, 'right'),
             (f'ROUND(N(J{r - 1})+H{r}-I{r},2)', MON, 'right'), (D(I('销', 'bz'), I('入', 'bz'), I('流', 'zh')), None, 'left')]
        for i, (f, fm, h) in enumerate(V, 1):
            st(r, i, f'=IF({x}=0,"",{f})', i, fmt=fm, h=h, box=False, bold=i == 10)
    grid(ws, f'A7:K{end}', '$A7'); hide(ws, 'L', 'M', 'N', 'O', 'P'); ws.freeze_panes = 'A6'; ws.print_title_rows = '1:5'
    ws.oddFooter.left.text = '对方确认（盖章）：'; ws.oddFooter.center.text = '日期：'; ws.oddFooter.right.text = '第 &P 页，共 &N 页'


# ---------- 经营汇总 ----------
def business(bk):
    ws = sheet(bk.wb, '经营汇总', '="经营汇总 · "&管理年度&" 年"', '出货、入库按单据日期，收付款按流水日期。只列到首页那个月。经营粗算没有算库存变化和折旧，只当参考。', [40] + [14.5] * 13, '1F4E79')
    for i, t in enumerate(['项目'] + [f'{m} 月' for m in range(1, 13)] + ['全年合计'], 1):
        head(ws, (4, i), t)
    ws.row_dimensions[4].height = 24
    r = [5]; at = {}
    def sec(t):
        for i in range(1, 15):
            ws.cell(r[0], i).fill = GREEN
        put(ws, f'A{r[0]}', t, bold=True, bg=GREEN, color='FFFFFF', box=False); r[0] += 1
    def row(key, t, f, tot='sum', bold=False, blank=False):
        x = r[0]; at[key] = x
        put(ws, f'A{x}', t, bold=bold, bg=SUB if bold else AUTO)
        for m in range(1, 13):
            L_ = CL(1 + m)
            v = f(m, L_)
            put(ws, f'{L_}{x}', f'=IF({m}>看月,"",{("IF($A%d=" % x + chr(34) * 2 + "," + chr(34) * 2 + ",") if blank else ""}{v}{")" if blank else ""})', MON, 'right', bold, SUB if bold else None)
        put(ws, f'N{x}', f'=IF($A{x}="","",ROUND(SUM(B{x}:M{x}),2))' if tot == 'sum' else f'=INDEX(B{x}:M{x},看月)', MON, 'right', True, SUB); r[0] += 1
    me = lambda m: f'DATE(管理年度,{m}+1,0)'
    sec('一、客户')
    row('出', '出货（应收增加）', lambda m, c: f'ROUND(SUMIF(销_mk,{m},销_ok),2)'); row('收', '收客户款（扣掉退款）', lambda m, c: f'ROUND(SUMIF(流_mk,{m},流_ar),2)')
    row('收余', '月末应收余额（扣掉预收）', lambda m, c: f'ROUND(SUM(客_期)+SUMIF(销_rq,"<="&{me(m)},销_ok)-SUMIF(流_rq,"<="&{me(m)},流_ar),2)', 'last', True)
    sec('二、供应商')
    for i in range(1, N_LX + 1):
        row(f'类{i}', f'=IF(INDEX(入型表,{i})="","","入库 · "&INDEX(入型表,{i}))', lambda m, c, i=i: f'ROUND(SUMIFS(入_ok,入_mk,{m},入_lx,INDEX(入型表,{i})),2)', blank=True)
    row('入', '入库合计（应付增加）', lambda m, c: f'ROUND(SUMIF(入_mk,{m},入_ok),2)', bold=True); row('付', '付供应商款（扣掉退回）', lambda m, c: f'ROUND(SUMIF(流_mk,{m},流_ap),2)')
    row('付余', '月末应付余额（扣掉预付）', lambda m, c: f'ROUND(SUM(供_期)+SUMIF(入_rq,"<="&{me(m)},入_ok)-SUMIF(流_rq,"<="&{me(m)},流_ap),2)', 'last', True)
    sec('三、经营粗算')
    row('费', '费用（类别「归到」＝费用）', lambda m, c: f'ROUND(SUMIFS(流_zc,流_mk,{m},流_wl,3)-SUMIFS(流_sr,流_mk,{m},流_wl,3),2)'); row('其', '其他收入', lambda m, c: f'ROUND(SUMIFS(流_sr,流_mk,{m},流_wl,4)-SUMIFS(流_zc,流_mk,{m},流_wl,4),2)')
    row('粗', '粗算结余＝出货＋其他收入－入库－费用', lambda m, c: f'ROUND({c}{at["出"]}+{c}{at["其"]}-{c}{at["入"]}-{c}{at["费"]},2)', bold=True)
    sec('四、资金')
    row('资', '月末资金总额', lambda m, c: f'月度汇报表!$G${4 + m}', 'last', True)
    r[0] += 1; x0 = r[0]
    for i, t in enumerate(['五、业务员（本年）', '出货', '收款', '现在没收', '超期没收'], 1):
        head(ws, (x0, i), t)
    for i in range(1, 21):
        x = x0 + i
        put(ws, f'A{x}', f'=IF({i}>COUNTIF(业务表,"?*"),IF({i}=COUNTIF(业务表,"?*")+1,"没写业务员 / 不在名单",""),INDEX(业务表,{i}))', box=False)
        nm = f'$A{x}'; other = f'{i}=COUNTIF(业务表,"?*")+1'
        for j, (all_, one) in enumerate((('SUMIF(销_mk,">0",销_ok)', f'SUMIFS(销_ok,销_mk,">0",销_yw,{nm})'), ('SUMIF(流_mk,">0",流_ar)', f'SUMIFS(流_ar,流_mk,">0",流_yw,{nm})'), ('SUM(销_rm)', f'SUMIF(销_yw,{nm},销_rm)'),
                                         ('SUMIFS(销_rm,销_rq,"<"&截止日-提醒天数)', f'SUMIFS(销_rm,销_rq,"<"&截止日-提醒天数,销_yw,{nm})'))):
            c = CL(2 + j)
            put(ws, f'{c}{x}', f'=IF({nm}="","",IF({other},ROUND({all_}-SUM({c}${x0}:{c}{x - 1}),2),ROUND({one},2)))', MON, 'right', box=False)
    grid(ws, f'A{x0 + 1}:E{x0 + 20}', f'$A{x0 + 1}')
    ws.freeze_panes = 'B5'; ws.print_title_rows = '1:4'
    bk.at = at


# ---------- 首页 ----------
def home(bk):
    ws = sheet(bk.wb, '首页', '门业出纳往来 · 报表本', '只连【门业-1_录入本】。录入本存盘以后打开这本，提示更新链接时点「更新」。这一本不录数，只在黄格选年份、月份。', [2, 19, 17, 19, 17, 19, 17, 19, 17, 2.5, 24, 15, 52], '1F3864', home=False)
    lab(ws, 'B4', '看哪一年'); pick(ws, 'C4'); lab(ws, 'B5', '看哪一月'); pick(ws, 'C5', '"1,2,3,4,5,6,7,8,9,10,11,12"')
    put(ws, 'D4', '空着＝自动看最近录到的那个月。写 2026 这样的年份，所有报表一起换。', size=9, color='8B5E00', box=False)
    put(ws, 'D5', '="现在看 "&管理年度&" 年 "&看月&" 月，数算到 "&TEXT(截止日,"yyyy/mm/dd")', bold=True, color='C00000', size=11, box=False)
    def bar(r, c1, c2, t, bg=BLUE):
        for c in range(c1, c2 + 1):
            ws.cell(r, c).fill = bg
        put(ws, (r, c1), t, bold=True, size=11, bg=bg, color='FFFFFF', box=False); ws.row_dimensions[r].height = 22
    bar(7, 2, 9, '资金'); bar(10, 2, 9, '客户', GREEN); bar(13, 2, 9, '供应商', GOLD)
    d = '管理年度,看月'
    K = {8: [('资金总额', 'ROUND(SUMIFS(账户期初,账户启用,"<="&截止日)+SUMIF(流_rq,"<="&截止日,流_sr)-SUMIF(流_rq,"<="&截止日,流_zc),2)'), ('本月收入', '月度汇报表!INDEX'), ('本月支出', ''), ('内部转账两头差', '')],
         11: [('没收的货款', 'ROUND(SUM(客_没),2)'), ('预收 / 订金', 'ROUND(SUM(客_预),2)'), ('本月出货', 'ROUND(SUM(客_出)-SUM(客_出0),2)'), ('本月收客户款', 'ROUND(SUM(客_收)-SUM(客_收0),2)')],
         14: [('没付的货款', 'ROUND(SUM(供_没),2)'), ('预付', 'ROUND(SUM(供_预),2)'), ('本月入库', 'ROUND(SUM(供_出)-SUM(供_出0),2)'), ('本月付供应商', 'ROUND(SUM(供_收)-SUM(供_收0),2)')]}
    K[8][1] = ('本月收入', 'INDEX(月度汇报表!$B$5:$B$16,看月)'); K[8][2] = ('本月支出', 'INDEX(月度汇报表!$C$5:$C$16,看月)'); K[8][3] = ('本月内部转账两头差', 'ROUND(INDEX(月度汇报表!$E$5:$E$16,看月)-INDEX(月度汇报表!$F$5:$F$16,看月),2)')
    for r, xs in K.items():
        ws.row_dimensions[r].height = 28
        for j, (t, f) in enumerate(xs):
            lab(ws, f'{CL(2 + 2 * j)}{r}', t, AUTO); put(ws, f'{CL(3 + 2 * j)}{r}', '=' + f, MON, 'right', True, size=12)
    bar(17, 2, 9, '检查（都是「通过」就行）')
    for a, b, t in (('B', 'D', '查什么'), ('E', 'E', '结果'), ('F', 'F', '数'), ('G', 'I', '怎么处理')):
        for c in range(CI(a), CI(b) + 1):
            head(ws, (18, c), None)
        head(ws, f'{a}18', t); a != b and ws.merge_cells(f'{a}18:{b}18')
    lk = lambda c, r: f'N({bk.src(LK, f"${c}${r}")})'
    at = bk.at
    C = [('录入本里标 ※ 的（错的）', '+'.join(lk('D', r) for r in (5, 6, 7)) + '+' + lk('B', 9), '※要改', '到录入本看「核对」栏的红字'), ('录入本里标 △ 的（提醒）', '+'.join(lk('E', r) for r in (5, 6, 7)), '△看一下', '到录入本看「核对」栏的黄字，没问题就不用管'),
         ('录了数、但那行没有公式', '+'.join(lk('G', r) for r in (5, 6, 7)), '※要改', '从上面整行复制下来再填'),
         ('取数对不对得上（录入本几行－取到几行）', '+'.join(f'ABS({s}!$E$2-{s}!$E$3)' for s in ('取_流水', '取_销售', '取_入库')), '※错位', '录入本插行、删行时这本要先关掉。不要存盘，关掉重开再更新链接'),
         ('月度汇报表：各账户月末余额＝资金总额', '月度汇报表!$G$42-ROUND(SUMIFS(账户期初,账户启用,"<="&EOMONTH(月度汇报表!$B$20,0))+SUMIF(流_rq,"<="&EOMONTH(月度汇报表!$B$20,0),流_sr)-SUMIF(流_rq,"<="&EOMONTH(月度汇报表!$B$20,0),流_zc),2)', '※对不上', '多半是有流水没选对账户'),
         ('内部转账两头相等（本年）', '月度汇报表!$E$17-月度汇报表!$F$17', '※有一头没录', '到【月度汇报表】看是哪个月'),
         ('应收：各客户余额＝期初＋出货－收款', f'ROUND(SUM(客_余)-INDEX(经营汇总!$B${at["收余"]}:$M${at["收余"]},看月),2)+客_放不下', '※对不上', '没登记的客户太多，登记到【基础资料】'), ('应付：各供应商余额＝期初＋入库－付款', f'ROUND(SUM(供_余)-INDEX(经营汇总!$B${at["付余"]}:$M${at["付余"]},看月),2)+供_放不下', '※对不上', '没登记的供应商太多，登记到【基础资料】'),
         ('应收明细没收的＋期初没清的＝应收汇总', 'ROUND(SUM(客_没)-SUM(销_rm)-SUM(客_期剩),2)', '△看一下', '有客户退的钱比收的多，看应收汇总「期初欠款还没清」那栏')]
    r = 19
    for t, f, bad, how in C:
        put(ws, f'B{r}', t); ws.merge_cells(f'B{r}:D{r}'); put(ws, f'F{r}', '=' + f, MON if '＝' in t or '相等' in t else '#,##0', 'right')
        put(ws, f'E{r}', f'=IF(ABS(F{r})<0.005,"通过","{bad}")', h='center', bold=True)
        put(ws, f'G{r}', how, size=9, color='8B5E00'); ws.merge_cells(f'G{r}:I{r}')
        for c in 'CDHI':
            ws[f'{c}{r}'].border = BOX
        r += 1
    for sh, s, warn in ((LS, '取_流水', 600), (XS, '取_销售', 500), (RK, '取_入库', 600)):
        put(ws, f'B{r}', f'【{sh}】离取数上限还有几行'); ws.merge_cells(f'B{r}:D{r}'); put(ws, f'F{r}', f'={s}!$B$3-{s}!$B$2', '#,##0;[Red]-#,##0;0', 'right')
        put(ws, f'E{r}', f'=IF(F{r}<0,"※超过了",IF(F{r}<{warn},"※快满了","够用"))', h='center', bold=True)
        put(ws, f'G{r}', f'快满了：取消隐藏「{s}」，复制最后一整行往下贴', size=9, color='8B5E00'); ws.merge_cells(f'G{r}:I{r}')
        for c in 'CDHI':
            ws[f'{c}{r}'].border = BOX
        r += 1
    marks(ws, f'E19:E{r - 1}')
    # 欠款最多的
    bar(r + 1, 2, 9, '欠得最多的（没收 / 没付，前 8 家）'); b = r + 2
    for a, t in (('B', '客户'), ('D', '月末余额'), ('E', '超过 60 天的'), ('F', '供应商'), ('H', '月末余额'), ('I', '超过 60 天的')):
        head(ws, f'{a}{b}', t, GREEN if a < 'F' else GOLD)
    head(ws, f'C{b}', None, GREEN); head(ws, f'G{b}', None, GOLD); ws.merge_cells(f'B{b}:C{b}'); ws.merge_cells(f'F{b}:G{b}')
    for k in range(1, 9):
        x = b + k
        for q, c in (('客', 'BCDE'), ('供', 'FGHI')):
            ix = f'MATCH({k},{q}_次,0)'
            put(ws, f'{c[0]}{x}', f'=IFERROR(INDEX({q}_名,{ix}),"")'); ws[f'{c[1]}{x}'].border = BOX; ws.merge_cells(f'{c[0]}{x}:{c[1]}{x}')
            put(ws, f'{c[2]}{x}', f'=IFERROR(INDEX({q}_余,{ix}),"")', MON, 'right'); put(ws, f'{c[3]}{x}', f'=IFERROR(INDEX({q}_a3,{ix})+INDEX({q}_a4,{ix})+INDEX({q}_期剩,{ix}),"")', MON, 'right')
    # 目录
    bar(7, 11, 13, '报表目录（点名字就过去）')
    T = [('汇报表', '资金日报（31 天）、货币资金日报表、多帐户资金汇总'), ('月度汇报表', '12 个月收支、每个账户当月收支'), ('收支分类报表', '35 个收支类别 × 12 个月'), ('收支报表', '按客户、类别、供应商 × 12 个月'), ('任意时间段收支报表', '自己选起止日期'), ('账户明细', '选一个账户看每一笔、余额'),
         ('应收汇总', '每个客户：月初、出货、收款、余额、账龄'), ('应收明细', '每一单收了多少、还差多少；没出货的订金'), ('应付汇总', '每个供应商：月初、入库、付款、余额、账龄'), ('应付明细', '每张送货单付了多少、还差多少'), ('对账单', '选一家，打印给对方核对'), ('经营汇总', '出货、入库、费用、资金按月；8 种入库；业务员'), ('报表说明', '每个数怎么来的')]
    for i, (n, t) in enumerate(T):
        x = 8 + i
        link(ws, f'K{x}', n, n); put(ws, f'L{x}', t, size=9, color='595959', box=False)
    x = 23
    bar(x, 11, 13, '超期提醒')
    put(ws, f'K{x + 1}', '="客户超过 "&提醒天数&" 天没收"'); put(ws, f'L{x + 1}', '=ROUND(SUMIFS(销_rm,销_rq,"<"&截止日-提醒天数),2)', MON, 'right', True); put(ws, f'M{x + 1}', '=COUNTIFS(销_rm,">0",销_rq,"<"&截止日-提醒天数)&" 单，看【应收明细】选「超期没收的」"', size=9, box=False)
    put(ws, f'K{x + 2}', '="供应商超过 "&提醒天数&" 天没付"'); put(ws, f'L{x + 2}', '=ROUND(SUMIFS(入_rm,入_rq,"<"&截止日-提醒天数),2)', MON, 'right', True); put(ws, f'M{x + 2}', '看【应付明细】选「超期没付的」', size=9, box=False)
    put(ws, f'K{x + 3}', '客户期初欠款还没清'); put(ws, f'L{x + 3}', '=ROUND(SUM(客_期剩),2)', MON, 'right', True)
    ws.freeze_panes = 'A6'


def readme(bk):
    ws = sheet(bk.wb, '报表说明', '报表说明', '每个数怎么来的。录数的说明在录入本【使用说明】。', [26, 110], '595959', land=False)
    X_ = [('怎么更新', '录入本存盘 → 打开这本 → 提示更新链接时点「更新」。没提示：数据 → 编辑链接（WPS：数据 → 编辑链接）→ 更新值。录入本不用开着。'),
          ('看以前的月份', '首页选年份、月份。所有报表一起换到那个月，余额也是那个月底的。'),
          ('资金的几张表', '跟你原来的资金日报表一样，账户改成 20 个位置，日期默认跟首页，也可以直接改。收入、支出不含内部转账。'),
          ('原表改正的一处', '【收支报表】的「未列示」，原来从 3 月起会多减前面几个月的数，这里改成只减当月。'),
          ('应收怎么算', '应收余额 ＝ 期初应收 ＋ 出货金额 － 收款。出货金额取系统导出表的 CA 栏（出货收款金额），按出货日期（BY 栏）算。'),
          ('收款冲哪一单', '写了订单号或送货单号：冲那一单，多出来的冲别的。没写单号：从期初欠款、最早出货的单开始冲。订金写了单号、货还没出：先挂预收，出货以后自动冲。'),
          ('应付怎么算', '应付余额 ＝ 期初应付 ＋ 入库 － 付款。入库按「送货单金额」，没填就按数量（或面积）× 单价。没填回货日期的不算。'),
          ('账龄', '从出货（回货）那天数到「算到」那天。期初欠款没有日期，单独一栏。'),
          ('没登记的客户、供应商', f'出货、入库、流水里出现、但【基础资料】没有的名字，自动接在后面（客户 {N_KH2} 家、供应商 {N_GY2} 家以内）。名字差一个字会变成两家，看录入本的黄字提醒。'),
          ('经营粗算', '出货 ＋ 其他收入 － 入库 － 费用。没有算库存变化、折旧，跟利润不是一回事。'),
          ('取数上限', f'数据录入 {CAP[LS]:,} 行、销售出货 {CAP[XS]:,} 行、采购入库 {CAP[RK]:,} 行。首页会提醒还剩多少。扩展：取消隐藏对应的「取_」表 → 复制最后一整行 → 往下粘贴几千行 → 再隐藏。'),
          ('报表列不下时', f'应收汇总 {N_HZ[1]} 家、应付汇总 {N_HZ[2]} 家、明细 {N_MX[1]} 行、对账单和账户明细 {N_DZ} 行。超过会写在表上面；合计是全部的，不会少。要多列：选最后一整行复制往下贴。')]
    for i, (a, b) in enumerate(X_, 4):
        put(ws, f'A{i}', a, bold=True, bg=AUTO); put(ws, f'B{i}', b, wrap=True); ws.row_dimensions[i].height = 20 * max(1, -(-len(b) * 2 // 118)) + 6


def build_views(bk):
    account(bk); party(bk, 1); detail(bk, 1); party(bk, 2); detail(bk, 2); statement(bk); business(bk); home(bk); readme(bk)
