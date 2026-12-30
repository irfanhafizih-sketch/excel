"""演唱会模板的报表本 → 芊诺科技报表本（加长取数、分公司利润表、发票跟进）"""
import openpyxl, copy, re, warnings
warnings.filterwarnings('ignore')
from openpyxl.styles import PatternFill, Font, Alignment, Border
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.packaging.relationship import Relationship
from openpyxl.utils import get_column_letter as L, column_index_from_string as N
from eng import *; from cfg import *
MIR = {'资金镜像': ('资金台账', 'zj', 2000), '销售镜像': ('销售单', 'xs', 1500), '租赁镜像': ('租赁单', 'zl', 800), '采购镜像': ('采购入库', 'cg', 300), '调整镜像': ('库存调整', 'tz', 120), '资产镜像': ('资产登记', 'zc', 150), '费用镜像': ('费用登记', 'fy', 200), '往来调整镜像': ('往来调整', 'wt', 120), '工资镜像': ('工资表', 'gz', 300), '手工镜像': ('手工凭证', 'sg', 200)}
NL = 300        # 清单最多列几家
LINES = [('主营业务收入—销售', -1, [(21, 1, 21, 1)]), ('主营业务收入—租赁', -1, [(21, 2, 21, 2)]), ('其他业务收入', -1, [(21, 3, 22, 3)]),
         ('主营业务成本—销售', 1, [(24, 1, 24, 1)]), ('主营业务成本—租赁', 1, [(24, 2, 24, 2)]), ('其他（公共的成本）', 1, [(24, 3, 25, 3)]),
         ('税金及附加', 1, [(26, 1, 26, 3)]), ('销售费用', 1, [(27, 1, 27, 3)]), ('管理费用', 1, [(28, 1, 28, 3)]), ('财务费用', 1, [(29, 1, 29, 3)]),
         ('营业外收入', -1, [(23, 1, 23, 3)]), ('营业外支出', 1, [(30, 1, 30, 3)]), ('所得税费用', 1, [(31, 1, 31, 3)])]
PLROW = [6, 7, 8, 10, 11, 12, 13, 14, 16, 17, 19, 20, 22]      # 利润表里对应的行


def build(src, ew, eops, new, LAY, out=None):
    wb = openpyxl.load_workbook(src); q = lambda s: f"'{s}'!"
    o = {}
    for m, (s, p, old) in MIR.items():
        n = CAP[s] - old
        if n: o[m] = dict(rows=[(old + 2, n)])
    dn, yn = NDW - DW0, NYG - YG0
    o['主档镜像'] = dict(grow=[(21, 30, 301, dn), (32, 38, 41, yn)])
    o['往来底稿'] = dict(rows=[(303, dn)], grow=[(1, 60, 302, dn)])
    o['员工底稿'] = dict(rows=[(2402, yn * 60)], grow=[(1, 20, 2401, yn * 60)])
    o['往来余额'] = dict(rows=[(307, dn)], grow=[(1, 60, 306, dn)])
    o['员工业绩'] = dict(rows=[(47, yn)], grow=[(1, 60, 46, yn)])
    o['工资汇总'] = dict(rows=[(46, yn)], grow=[(1, 60, 45, yn)])
    o['经营分析'] = dict(grow=[(39, 46, 426, dn), (49, 55, 200, yn)])
    o['首页'] = dict(rows=[(33, 2), (43, 3), (46, 1), (56, 1)], grow=[(1, 8, 32, 2)])
    R = Ops(o); apply(wb, R, eops)
    for m, (s, p, old) in MIR.items():
        n = CAP[s] - old
        if n: extend(wb[m], 1, wb[m].max_column, old + 1, n)
    extend(wb['主档镜像'], 21, 30, 301, dn); extend(wb['主档镜像'], 32, 38, 41, yn)
    extend(wb['往来底稿'], 1, wb['往来底稿'].max_column, 302, dn)
    extend(wb['员工底稿'], 1, 10, 2401, yn * 60, step=60)
    extend(wb['往来余额'], 1, wb['往来余额'].max_column, 306, dn)
    extend(wb['员工业绩'], 1, wb['员工业绩'].max_column, 46, yn)
    extend(wb['工资汇总'], 1, wb['工资汇总'].max_column, 45, yn)
    extend(wb['经营分析'], 39, 46, 426, dn); extend(wb['经营分析'], 49, 55, 200, yn)
    nm = lambda k, v: wb.defined_names.__setitem__(k, DefinedName(k, attr_text=v))
    msg = {ew['提示文字'].cell(r, 3).value: r for r in range(2, 140)}
    TX = lambda k: f"N('[1]提示文字'!$D${msg[k]})"
    # ── 公司、管库存、公司码
    z = wb['主档镜像']
    def col(ws, c, head, name, f, r2, src=None):
        ws.cell(1, c).value = head; ws.cell(1, c)._style = copy.copy(ws.cell(1, 1)._style)
        for r in range(2, r2 + 1): ws.cell(r, c).value = f(r); ws.cell(r, c)._style = copy.copy(ws.cell(2, 1)._style)
        nm(name, f"'{ws.title}'!${L(c)}$2:${L(c)}${r2}")
    nm('src_2_gs', "'[1]基础资料'!$A$1:$A$10000"); col(z, 44, 'gs_name', '报公司', lambda r: '=INDEX(src_2_gs,ROW()+12)&""', 1 + NCO)
    c = next(c for c in range(1, 60) if ew['商品'].cell(3, c).value == '管库存码'); nm('src_4_kc', f"'[1]商品'!${L(c)}$1:${L(c)}$10000")
    col(z, 45, 'sp_stk', 'sp_stk', lambda r: '=N(INDEX(src_4_kc,ROW()+2))', 101)
    for m, (s, p, old) in MIR.items():
        if s in LAY:
            i = SEQ[s]; nm(f'src_{i}_gs', f"'[1]{s}'!${LAY[s]}$1:${LAY[s]}$10000"); ws = wb[m]
            col(ws, ws.max_column + 1, f'{p}_co', f'{p}_co', lambda r: f'=IF($A{r}=0,0,MAX(0,N(INDEX(src_{i}_gs,ROW()+2))))', CAP[s] + 1)
            nm(f'{p}_co', f"'{m}'!${L(ws.max_column)}$2:${L(ws.max_column)}${CAP[s] + 2}")
    # 不管库存的商品
    k = 0
    for r in range(2, 6002):
        x = wb['存货底稿'].cell(r, 4); a = re.sub(r'INDEX\(sp_ok,(\d+)\)=1', r'INDEX(sp_ok,\1)=1,INDEX(sp_stk,\1)=1', x.value); k += a != x.value; x.value = a
    assert k == 6000, k
    ws = wb['租赁镜像']; c = next(c for c in range(1, 60) if ws.cell(1, c).value == 'zl_out')
    for r in range(2, CAP['租赁单'] + 2):
        x = ws.cell(r, c); assert f',J{r},0)' in x.value; x.value = x.value.replace(f',J{r},0)', f',IF(INDEX(sp_stk,MAX(1,I{r}))=1,J{r},0),0)')
    # ── 发票镜像
    for s, m, p in (('销项发票', '销项镜像', 'xf'), ('进项发票', '进项镜像', 'jf')):
        ws = wb.create_sheet(m); ws.sheet_state = 'hidden'; e = CAP[s] + 1
        for j, (h, a) in enumerate((('flag', 'W'), ('ok', 'AD'), ('mi', 'Y'), ('co', 'Z'), ('p', 'AA'), ('amt', 'AB'), ('tax', 'AC')), 1):
            nm(f'src_{p}_{h}', f"'[1]{s}'!${a}$1:${a}$10000")
            col(ws, j, f'{p}_{h}', f'{p}_{h}', (lambda r: f'=N(INDEX(src_{p}_{h},ROW()+2))') if j == 1 else (lambda r: f'=IF($A{r}=0,0,N(INDEX(src_{p}_{h},ROW()+2)))'), e)
            nm(f'{p}_{h}', f"'{m}'!${L(j)}$2:${L(j)}${e + 1}")
        ws.cell(e + 1, 1).value = wb['资金镜像'].cell(CAP['资金台账'] + 2, 1).value
    company(wb, nm, col, TX); view_co(wb); view_inv(wb); home(wb, R, TX, msg)
    # ── 外部链接、抬头
    wb._external_links[0].file_link = Relationship(Type='http://schemas.openxmlformats.org/officeDocument/2006/relationships/externalLinkPath', Target=F1, TargetMode='External', Id='rId1')
    for ws in wb:
        if ws.sheet_state == 'visible':
            for row in ws.iter_rows(max_row=5, max_col=5):
                for x in row:
                    if isinstance(x.value, str) and '【示范版' in x.value: x.value = None
    wb['首页']['A1'].value = f'{NAME} · 首页（报表本）'; wb['利润表']['A1'].value = '利润表（五家公司合并）'; wb['资产负债表']['A1'].value = '资产负债表（五家公司合在一起）'
    # 大数字不要变成 ###：八位数、加粗都放得下
    for s, w in dict(利润表=15, 分公司利润表=16, 板块利润=15, 经营分析=15.5, 员工业绩=15, 工资汇总=14, 租赁汇总=15, 往来余额=15, 资金汇总=15.5, 费用明细=14.5, 科目余额表=16.5).items():
        ws = wb[s]; hd = {k: d for k, d in ws.column_dimensions.items()}
        for k, d in hd.items():
            if not d.hidden and 10.5 <= (d.width or 0) < w and k != 'A':
                num = any('0.00' in (ws.cell(r, openpyxl.utils.column_index_from_string(k)).number_format or '') for r in range(5, 24))
                if num: d.width = w
    ws = wb['经营分析']; ws['A2'].value = str(ws['A2'].value) + '商品现在没管库存、货款直接算成本，所以②的「毛利」没有扣货款，整体毛利看①。'; ws.row_dimensions[2].height = 50
    if out: wb.save(out)
    return wb, R


def company(wb, nm, col, TX):
    """公司底稿：每个月每家公司的直接数、分摊数"""
    ws = wb.create_sheet('公司底稿'); ws.sheet_state = 'hidden'; e = 1 + 12 * NCO
    rel = {'xs_kB': (21, 21), 'xs_kC': (24, 24), 'zl_kB': (21, 21), 'zl_kD': (22, 22), 'gz_kA': (27, 28)}
    T = [('zj_aB', 'zj_kB', 'zj_mi', 'zj_co'), ('xs_aB', 'xs_kB', 'xs_mi', 'xs_co'), ('xs_aC', 'xs_kC', 'xs_mi', 'xs_co'), ('zl_aB', 'zl_kB', 'zl_mi', 'zl_co'), ('zl_aD', 'zl_kD', 'zl_mr', 'zl_co'), ('fy_aA', 'fy_kA', 'fy_mi', 'fy_co'), ('wt_aA', 'wt_kA', 'wt_mi', 'wt_co'), ('wt_aB', 'wt_kB', 'wt_mi', 'wt_co'), ('gz_aA', 'gz_kA', 'gz_mi', 'gz_co'), ('sg_aA', 'sg_kA', 'sg_mi', 'sg_co')]
    mm = lambda r: (r - 2) // NCO + 1; cc = lambda r: (r - 2) % NCO + 1
    col(ws, 1, 'gs_m', 'gs_m', mm, e); col(ws, 2, 'gs_c', 'gs_c', cc, e)
    col(ws, 3, 'gs_v', 'gs_v', lambda r: f'=IF(AND(TRIM(INDEX(报公司,B{r}))<>"",INDEX(ydd_v,A{r}+1)=1),1,0)', e)
    col(ws, 4, 'gs_mi', 'gs_mi', lambda r: f'=INDEX(ydd_lo,A{r}+1)', e)
    for i, (t, sg, ks) in enumerate(LINES):
        a1, s1, a2, s2 = ks[0]; k1, k2 = a1 * 10000 + s1, a2 * 10000 + s2
        def f(r):
            p = []
            for a, k, m, c in T:
                lo, hi = rel.get(k, (0, 99))
                if a2 < lo or a1 > hi: continue
                if k in ('xs_kB', 'xs_kC') and not k1 <= lo * 10000 + 1 <= k2: continue
                if k in ('zl_kB', 'zl_kD') and not k1 <= lo * 10000 + 2 <= k2: continue
                kk = f'{k},{k1}' if k1 == k2 else f'{k},">={k1}",{k},"<={k2}"'
                p.append(f'SUMIFS({a},{kk},{m},D{r},{c},B{r})')
            kk = f'fy_pk,{k1}' if k1 == k2 else f'fy_pk,">={k1}",fy_pk,"<={k2}"'
            p.append(f'SUMIFS(fy_am{mm(r)},{kk},fy_co,B{r})')
            return f'=IF(C{r}=0,0,ROUND({"-" if sg < 0 else ""}({"+".join(p)}),2))'
        col(ws, 5 + i, f'gs_d{i + 1}', f'gs_d{i + 1}', f, e)
    col(ws, 18, 'gs_rev', 'gs_rev', lambda r: f'=MAX(0,E{r}+F{r}+G{r})', e)
    col(ws, 19, 'gs_cum', 'gs_cum', lambda r: f'=IF(INDEX(gm_al,A{r})=0,0,' + ('' if cc(r) == 1 else f'S{r - 1}+') + f'R{r}/INDEX(gm_rev,A{r}))', e)
    for i in range(3, 13):
        if i == 10: pass
        def g(r):
            sh = f'INDEX(gm_s{i + 1},A{r})'; pre = '' if cc(r) == 1 else f'-ROUND({sh}*S{r - 1},2)'
            return f'=IF(C{r}=0,0,ROUND(ROUND({sh}*S{r},2){pre},2))'
        col(ws, 17 + i, f'gs_a{i + 1}', f'gs_a{i + 1}', g, e)
    for i in range(13):
        d = L(5 + i); a = L(17 + i)
        col(ws, 31 + i, f'gs_t{i + 1}', f'gs_t{i + 1}', lambda r: f'={d}{r}' if i < 3 else f'={d}{r}+{a}{r}', e)
    # 每个月一行：合并、共用、没分出去的
    b = 46
    col(ws, b, 'gm_m', 'gm_m', lambda r: r - 1, 13)
    for i in range(13):
        col(ws, b + 1 + i, f'gm_s{i + 1}', f'gm_s{i + 1}', lambda r: f"=ROUND('利润表'!{L(4 + r - 1)}{PLROW[i]}-SUMIFS(gs_d{i + 1},gs_m,{L(b)}{r}),2)", 13)
    col(ws, b + 14, 'gm_rev', 'gm_rev', lambda r: f'=SUMIFS(gs_rev,gs_m,{L(b)}{r})', 13)
    col(ws, b + 15, 'gm_al', 'gm_al', lambda r: f'=IF(AND({TX("分摊方式_公司")}=1,{L(b + 14)}{r}>0.005),1,0)', 13)
    for i in range(13):
        col(ws, b + 16 + i, f'gm_u{i + 1}', f'gm_u{i + 1}', lambda r: f'={L(b + 1 + i)}{r}' + ('' if i < 3 else f'-SUMIFS(gs_a{i + 1},gs_m,{L(b)}{r})'), 13)
    ws.cell(e + 2, 1).value = '公司底稿：每个月每家公司一行。d＝选了公司的收入、成本、费用；a＝共用的成本、费用按那个月的收入比例分过来的；t＝合计。右边每个月一行：s＝共用的（合并利润表减各公司直接的），u＝没分出去的。'


def styles(wb):
    a, b = wb['利润表'], wb['员工业绩']
    return dict(t=a['A1'], n=a['A2'], p=a['A3'], h=a['A4'], l=a['A6'], v=a['C6'], L=a['A5'], V=a['C5'], s=b['A4'], y=b['B49' if b['B49'].fill.fgColor.rgb == 'FFFFF7E0' else 'B' + str(49 + NYG - YG0)])


def view_co(wb):
    S = styles(wb); ws = wb.create_sheet('分公司利润表', 2); ws.sheet_properties.tabColor = '001F4E79'
    def put(r, c, v, s, nf=None, al=None):
        x = ws.cell(r, c)
        if type(x).__name__ == 'MergedCell': return x
        x.value = v; x._style = copy.copy(S[s]._style)
        if nf: x.number_format = nf
        if al: x.alignment = al
        return x
    W = 3 + NCO
    for c in range(1, W + 1): put(1, c, None, 't'); put(2, c, None, 'n')
    ws['A1'].value = '分公司利润表'; ws['A2'].value = '每家公司的收入、工资、税费按录入本的「公司」归；没写公司的成本、费用是共用的，按当月各公司收入的比例分（录入本【基础资料】⑤可以改成不分摊）。没写公司的收入不分，单独列一栏。合并＝【利润表】。'
    ws['A2'].alignment = Alignment(wrap_text=True, vertical='center'); ws.merge_cells(start_row=2, start_column=1, end_row=2, end_column=W); ws.row_dimensions[2].height = 34; ws.row_dimensions[1].height = 26
    put(3, 1, '=报账套名&"　"&期间名', 'p')
    ROW = [('一、营业收入', 'sum', (1, 2, 3)), ('    主营业务收入—销售', 1), ('    主营业务收入—租赁', 2), ('    其他业务收入（租赁赔偿等）', 3), ('减：营业成本', 'sum', (4, 5, 6)), ('    主营业务成本—销售', 4), ('    主营业务成本—租赁', 5), ('    其他（公共的成本、其他业务成本）', 6), ('    税金及附加', 7), ('    销售费用', 8), ('    管理费用', 9), ('    财务费用', 10), ('二、营业利润', 'op'), ('加：营业外收入', 11), ('减：营业外支出', 12), ('三、利润总额', 'tp'), ('减：所得税费用', 13), ('四、净利润', 'np')]
    NF = '#,##0.00;[Red]-#,##0.00;"-"'; ctr = Alignment(horizontal='center', vertical='center', wrap_text=True)
    def lines(r0, cols):
        """r0＝第一行；cols＝[(栏, 取第 i 个项目的公式, 这一栏有没有内容)]"""
        for k, x in enumerate(ROW):
            r = r0 + k; big = not isinstance(x[1], int); put(r, 1, x[0], 'L' if big else 'l')
            for c, f, on in cols:
                C = L(c); g = lambda i: f'{C}{r0 + i}'
                v = f(x[1]) if not big else f'{g(1)}+{g(2)}+{g(3)}' if k == 0 else f'{g(5)}+{g(6)}+{g(7)}' if k == 4 else f'{g(0)}-{g(4)}-{g(8)}-{g(9)}-{g(10)}-{g(11)}' if x[1] == 'op' else f'{g(12)}+{g(13)}-{g(14)}' if x[1] == 'tp' else f'{g(15)}-{g(16)}'
                put(r, c, f'=IF({on},{v},"")' if on else f'={v}', 'V' if big else 'v', NF)
        return r0 + len(ROW)
    def head(r, t, note):
        put(r, 1, t, 's'); put(r + 1, 1, '项目', 'h', al=ctr); put(r + 1, 2, '合并', 'h', al=ctr); put(r + 1, 3, '没写公司的收入、\n没分的共用', 'h', al=ctr); ws.row_dimensions[r + 1].height = 32
        for c in range(1, NCO + 1): put(r + 1, 3 + c, f'=INDEX(报公司,{c})&""', 'h', al=ctr)
    P = {1: 6, 2: 7, 3: 8, 4: 10, 5: 11, 6: 12, 7: 13, 8: 14, 9: 16, 10: 17, 11: 19, 12: 20, 13: 22}
    def block(r, t, cum):
        head(r, t, ''); r0 = r + 2; pc = 'D' if cum else 'C'
        cs = [(2, lambda i: f"'利润表'!${pc}${P[i]}", None), (3, (lambda i: f'SUMIFS(gm_u{i},gm_m,"<="&选月)') if cum else (lambda i: f'INDEX(gm_u{i},选月)'), None)]
        for c in range(1, NCO + 1):
            cs.append((3 + c, (lambda i, c=c: f'SUMIFS(gs_t{i},gs_c,{c},gs_m,"<="&选月)') if cum else (lambda i, c=c: f'INDEX(gs_t{i},(选月-1)*{NCO}+{c})'), f'{L(3 + c)}${r + 1}<>""'))
        e = lines(r0, cs)
        put(e, 1, '  其中：分过来的共用成本、费用', 'l'); put(e + 1, 1, '  收入占比', 'l'); put(e + 2, 1, '  净利率', 'l')
        for c in range(2, W + 1):
            C = L(c); on = f'{C}${r + 1}<>""' if c > 3 else 'TRUE'
            v = '""' if c <= 3 else '+'.join((f'SUMIFS(gs_a{i},gs_c,{c - 3},gs_m,"<="&选月)' if cum else f'INDEX(gs_a{i},(选月-1)*{NCO}+{c - 3})') for i in (4, 5, 6, 7, 8, 9, 10, 12, 13)) + '-' + (f'SUMIFS(gs_a11,gs_c,{c - 3},gs_m,"<="&选月)' if cum else f'INDEX(gs_a11,(选月-1)*{NCO}+{c - 3})')
            put(e, c, f'=IF({on},{v},"")', 'v', NF)
            put(e + 1, c, f'=IF({on},IF(ABS($B{r0})<0.005,"",{C}{r0}/$B{r0}),"")', 'v', '0.0%')
            put(e + 2, c, f'=IF({on},IF(ABS({C}{r0})<0.005,"",{C}{r0 + 17}/{C}{r0}),"")', 'v', '0.0%')
        put(e + 3, 1, '核对：各公司＋没分的－合并（0 才对）', 'l'); put(e + 3, 2, f'=ROUND(SUM(C{r0}:{L(W)}{r0})-B{r0},2)+ROUND(SUM(C{r0 + 17}:{L(W)}{r0 + 17})-B{r0 + 17},2)', 'v', NF)
        ws.conditional_formatting.add(f'B{e + 3}', FormulaRule(formula=[f'ABS(B{e + 3})>0.005'], fill=PatternFill('solid', bgColor='FFFFC7CE')))
        return e + 5, e + 3
    r, k1 = block(5, '① 本月', False); r, k2 = block(r, '② 本年累计（1 月到选的月份）', True)
    # ③ 选一家公司看 12 个月
    put(r, 1, '③ 选一家公司看每个月（黄格空着＝第一家）', 's'); put(r + 1, 1, '公司', 'l'); y = put(r + 1, 2, None, 'y'); put(r + 1, 3, None, 'y'); ws.merge_cells(start_row=r + 1, start_column=2, end_row=r + 1, end_column=3)
    put(r + 1, 16, f'=IF(TRIM(B{r + 1}&"")="",1,IFERROR(MATCH(TRIM(B{r + 1}&""),报公司,0),0))', 'l'); sel = f'$P${r + 1}'
    put(r + 1, 4, f'=IF({sel}=0,"没有这家公司",INDEX(报公司,{sel})&"　"&选年&"年")', 'p')
    dv = DataValidation(type='list', formula1='报公司', allow_blank=True, showErrorMessage=False); ws.add_data_validation(dv); dv.add(y.coordinate)
    put(r + 2, 1, '项目', 'h', al=ctr); put(r + 2, 2, '全年合计', 'h', al=ctr)
    for m in range(1, 13): put(r + 2, 2 + m, f'{m}月', 'h', al=ctr)
    cs = [(2, lambda i: f'SUM(C{{r}}:N{{r}})', None)] + [(2 + m, lambda i, m=m: f'SUMIFS(gs_t{i},gs_c,{sel},gs_m,{m})', None) for m in range(1, 13)]
    e = lines(r + 3, cs)
    for q in range(r + 3, e): 
        x = ws.cell(q, 2); x.value = x.value.replace('{r}', str(q)) if '{r}' in str(x.value) else x.value
    ws.column_dimensions['A'].width = 36
    for c in range(2, 15): ws.column_dimensions[L(c)].width = 16
    ws.column_dimensions['P'].hidden = True; ws.freeze_panes = 'B5'; ws.print_area = f'A1:N{e}'
    ws.page_setup.orientation = 'landscape'; ws.page_setup.paperSize = 9; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
    ws.sheet_view.showGridLines = wb['利润表'].sheet_view.showGridLines; wb._co = (k1, k2)


def view_inv(wb):
    S = styles(wb); ws = wb.create_sheet('发票跟进', wb.sheetnames.index('往来余额') + 1); ws.sheet_properties.tabColor = '00548235'
    NF = '#,##0.00;[Red]-#,##0.00;"-"'; ctr = Alignment(horizontal='center', vertical='center', wrap_text=True)
    def put(r, c, v, s, nf=None, al=None):
        x = ws.cell(r, c)
        if type(x).__name__ == 'MergedCell': return x
        x.value = v; x._style = copy.copy(S[s]._style)
        if nf: x.number_format = nf
        if al: x.alignment = al
    for c in range(1, 15): put(1, c, None, 't'); put(2, c, None, 'n')
    ws['A1'].value = '发票跟进'; ws['A2'].value = '发票只用来跟进，不影响利润：看每家公司开了多少、收到多少，哪个客户还没给他开票，哪个供应商还没给发票。②③是开账到选的月份累计，按还没开、还没收到的金额从大到小排。'
    ws['A2'].alignment = Alignment(wrap_text=True, vertical='center'); ws.merge_cells('A2:N2'); ws.row_dimensions[1].height = 26; ws.row_dimensions[2].height = 34; put(3, 1, '=报账套名&"　"&期间名', 'p')
    put(4, 1, '① 每家公司（价税合计）', 's')
    H = ['公司', '本月开出', '本月收到', '本年开出', '本年收到', '本年销项税额', '本年进项税额', None, '本年账上收入', '收入减开出的发票\n（正数＝还没开票）']
    for c, h in enumerate(H, 1):
        if h: put(5, c, h, 'h', al=ctr)
    ws.row_dimensions[5].height = 34
    yr = lambda p, h, c: f'SUMIFS({p}_{h},{p}_co,{c},{p}_mi,">="&年起序,{p}_mi,"<="&末序,{p}_ok,1)'; mo = lambda p, c: f'IF(凭月=0,0,SUMIFS({p}_amt,{p}_co,{c},{p}_mi,凭月,{p}_ok,1))'
    for i in range(1, NCO + 2):
        r = 6 + i; c = i if i <= NCO else 0; on = f'$A{r}<>""'
        put(r, 1, f'=INDEX(报公司,{i})&""' if c else '抬头不是这几家的', 'l')
        F = [mo('xf', c), mo('jf', c), yr('xf', 'amt', c), yr('jf', 'amt', c), yr('xf', 'tax', c), yr('jf', 'tax', c), None, (f'SUMIFS(gs_t1,gs_c,{c},gs_m,"<="&选月)+SUMIFS(gs_t2,gs_c,{c},gs_m,"<="&选月)+SUMIFS(gs_t3,gs_c,{c},gs_m,"<="&选月)' if c else 'SUMIFS(gm_u1,gm_m,"<="&选月)+SUMIFS(gm_u2,gm_m,"<="&选月)+SUMIFS(gm_u3,gm_m,"<="&选月)'), f'I{r}-D{r}']
        for k, f in enumerate(F, 2):
            if f: put(r, k, f'=IF({on},{f},"")', 'v', NF)
    put(6, 1, '合计', 'L')
    for k in (2, 3, 4, 5, 6, 7, 9, 10): put(6, k, f'=SUM({L(k)}7:{L(k)}{7 + NCO})', 'V', NF)
    r0 = 9 + NCO
    put(r0, 1, f'② 客户：开票跟进（最多列 {NL} 家）', 's'); put(r0, 9, f'③ 供应商：收票跟进（最多列 {NL} 家）', 's')
    for c, h in enumerate(['客户', '业务额（销售＋租赁）', '已经开的发票', '还没开的发票', '收到的钱', '月末应收', '月末预收', None, '供应商', '账单＋直接付的费用', '收到的发票', '还没收到的发票', '付出去的钱', '月末应付'], 1):
        if h: put(r0 + 1, c, h, 'h', al=ctr)
    ws.row_dimensions[r0 + 1].height = 34; h1 = r0 + 4; h2 = h1 + NDW - 1; e = h1 + NL - 1
    put(r0 + 2, 1, '合计', 'L'); put(r0 + 2, 9, '合计', 'L'); put(r0 + 3, 1, '  其中：名字没登记在【往来单位】的发票', 'l'); put(r0 + 3, 9, '  其中：名字没登记在【往来单位】的发票', 'l')
    # 底稿 AA 起：客户 AA..AI；供应商 AK..AS
    A = lambda c: f'${c}${h1}:${c}${h2}'
    hd = ['name', 'biz', 'inv', 'rec', 'ar', 'adv', 'flag', 'sk', 'idx']
    for k, h in enumerate(hd): put(h1 - 1, 27 + k, h, 'l'); put(h1 - 1, 37 + k, h if h != 'adv' else '-', 'l')
    for p in range(1, NDW + 1):
        r = h1 + p - 1; ok = f'INDEX(dw_ok,{p})=0'
        row = {27: f'=INDEX(dw_name,{p})&""', 28: f'=IF({ok},0,SUMIFS(xs_amtu,xs_p,{p},xs_mi,"<="&末序,xs_ok,1)+SUMIFS(zl_amtu,zl_p,{p},zl_mi,"<="&末序,zl_ok,1)+SUMIFS(zl_compu,zl_p,{p},zl_mr,">=1",zl_mr,"<="&末序,zl_ok,1))',
               29: f'=IF({ok},0,SUMIFS(xf_amt,xf_p,{p},xf_mi,"<="&末序,xf_ok,1))', 30: f'=IF(OR({ok},INDEX(dw_type_i,{p})<>1),0,-SUMIFS(zj_aB,zj_kB,INDEX(dw_kh,{p})*10000+{p},zj_mi,"<="&末序))', 31: f'=INDEX(wl_ar_m1,{p + 1})', 32: f'=INDEX(wl_adv_m1,{p + 1})',
               33: f'=IF(OR(ABS(AB{r})>0.005,ABS(AC{r})>0.005),1,0)', 34: f'=IF(AG{r}=1,ROUND(AB{r}-AC{r},2)-{p}/1000000,"")',
               37: f'=INDEX(dw_name,{p})&""', 38: f'=IF(OR({ok},INDEX(dw_type_i,{p})<>2),0,SUMIFS(fy_amt,fy_p,{p},fy_mi,"<="&末序,fy_ok,1)+SUMIFS(cg_aA,cg_p,{p},cg_mi,"<="&末序,cg_ok,1)+AT{r})', 39: f'=IF({ok},0,SUMIFS(jf_amt,jf_p,{p},jf_mi,"<="&末序,jf_ok,1))',
               40: f'=IF(OR({ok},INDEX(dw_type_i,{p})<>2),0,SUMIFS(zj_aB,zj_kB,INDEX(dw_kh,{p})*10000+{p},zj_mi,"<="&末序))+AT{r}', 41: f'=INDEX(wl_ap_m1,{p + 1})', 43: f'=IF(OR(ABS(AL{r})>0.005,ABS(AM{r})>0.005),1,0)', 44: f'=IF(AQ{r}=1,ROUND(AL{r}-AM{r},2)-{p}/1000000,"")',
               46: f'=IF(OR({ok},INDEX(dw_type_i,{p})<>2),0,SUMIFS(zj_aB,zj_p,{p},zj_ct,4,zj_bad,0,zj_ok,1,zj_mi,"<="&末序))'}
        if p <= NL:
            row[35] = f'=IFERROR(MATCH(LARGE({A("AH")},{p}),{A("AH")},0),0)'; row[45] = f'=IFERROR(MATCH(LARGE({A("AR")},{p}),{A("AR")},0),0)'
            for c, src in ((1, 'AA'), (2, 'AB'), (3, 'AC'), (4, None), (5, 'AD'), (6, 'AE'), (7, 'AF')): put(r, c, f'=IF($AI{r}=0,"",' + (f'B{r}-C{r})' if not src else f'INDEX({A(src)},$AI{r}))'), 'l' if c == 1 else 'v', None if c == 1 else NF)
            for c, src in ((9, 'AK'), (10, 'AL'), (11, 'AM'), (12, None), (13, 'AN'), (14, 'AO')): put(r, c, f'=IF($AS{r}=0,"",' + (f'J{r}-K{r})' if not src else f'INDEX({A(src)},$AS{r}))'), 'l' if c == 9 else 'v', None if c == 9 else NF)
        for c, v in row.items(): ws.cell(r, c).value = v
    t = r0 + 2; u = r0 + 3
    put(u, 3, '=SUMIFS(xf_amt,xf_p,0,xf_mi,"<="&末序,xf_ok,1)', 'v', NF); put(u, 11, '=SUMIFS(jf_amt,jf_p,0,jf_mi,"<="&末序,jf_ok,1)', 'v', NF)
    for c in (2, 4, 5, 6, 7): put(u, c, None, 'v', NF)
    for c in (10, 12, 13, 14): put(u, c, None, 'v', NF)
    for c, s in ((2, 'AB'), (5, 'AD'), (6, 'AE'), (7, 'AF')): put(t, c, f'=SUMIFS({A(s)},{A("AG")},1)', 'V', NF)
    put(t, 3, f'=SUMIFS({A("AC")},{A("AG")},1)+C{u}', 'V', NF); put(t, 4, f'=B{t}-C{t}', 'V', NF)
    for c, s in ((10, 'AL'), (13, 'AN'), (14, 'AO')): put(t, c, f'=SUMIFS({A(s)},{A("AQ")},1)', 'V', NF)
    put(t, 11, f'=SUMIFS({A("AM")},{A("AQ")},1)+K{u}', 'V', NF); put(t, 12, f'=J{t}-K{t}', 'V', NF)
    put(r0, 4, f'=IF(SUM({A("AG")})>{NL},"客户有 "&SUM({A("AG")})&" 家，只列前 {NL} 家","")', 'l'); put(r0, 12, f'=IF(SUM({A("AQ")})>{NL},"供应商有 "&SUM({A("AQ")})&" 家，只列前 {NL} 家","")', 'l')
    for c in (4, 12): ws.cell(r0, c).font = Font(name=ws.cell(r0, c).font.name, sz=10, b=True, color='FFC00000'); ws.cell(r0, c).border = Border()
    for c, w in zip(range(1, 15), [34, 16, 16, 16, 16, 16, 16, 3, 34, 18, 16, 16, 16, 16]): ws.column_dimensions[L(c)].width = w
    for c in range(27, 47): ws.column_dimensions[L(c)].hidden = True
    ws.freeze_panes = 'B4'; ws.print_area = f'A1:N{e}'; ws.page_setup.orientation = 'landscape'; ws.page_setup.paperSize = 9; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0
    ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True); ws.sheet_view.showGridLines = wb['利润表'].sheet_view.showGridLines; wb._inv = (t, u)


def home(wb, R, TX, msg):
    ws = wb['首页']; ws['B4'].value = 2026; ws['D4'].value = 11; cp = lambda r, s: [setattr(ws.cell(r, c), '_style', copy.copy(ws.cell(s, c)._style)) for c in range(1, 9)]
    fl = {'资金台账': 'zj', '销售单': 'xs', '租赁单': 'zl', '采购入库': 'cg', '库存调整': 'tz', '资产登记': 'zc', '费用登记': 'fy', '往来调整': 'wt', '工资表': 'gz', '手工凭证': 'sg', '销项发票': 'xf', '进项发票': 'jf'}
    MN = {s: m for m, (s, p, o) in MIR.items()}; MN.update({'销项发票': '销项镜像', '进项发票': '进项镜像'})
    for r, s in ((33, '销项发票'), (34, '进项发票')):
        cp(r, 32); ws.cell(r, 1).value = s; ws.cell(r, 2).value = '=' + TX('红字_' + s); ws.cell(r, 3).value = '=' + TX('注意_' + s); ws.cell(r, 4).value = '=' + TX('没公式_' + s); ws.row_dimensions[r].height = ws.row_dimensions[32].height
        ws.cell(r, 5).value = f'=MAX(0,{TX("已用_" + s)}-SUM({fl[s]}_flag))'
    for r in range(23, 35):
        s = ws.cell(r, 1).value; p = fl[s]; used = TX('已用_' + s) if s in ('销项发票', '进项发票') else re.search(r"N\('\[1\]提示文字'!\$D\$\d+\)", ws.cell(r, 5).value)[0]
        left = f'(ROWS({p}_flag)-1-{used})'
        nc = f'"有 "&{TX("没选公司_" + s)}&" 行没选公司（算在共用）"' if s in ('销售单', '租赁单', '工资表') else None
        tail = f'IF({TX("没选公司_" + s)}>0,{nc},"")' if nc else '""'
        ws.cell(r, 6).value = f'=IF(E{r}>0,"录入本有 "&E{r}&" 行报表本读不到：照使用说明把「{MN[s]}」加长",IF(D{r}>0,"有 "&D{r}&" 行没公式（插行时没复制整行），没算进去",IF({left}<=ROUND(ROWS({p}_flag)*0.1,0),"快到取数上限了：还能录 "&{left}&" 行，照使用说明把「{MN[s]}」加长",{tail})))'
    for q, (a, b) in enumerate((("分公司利润表合计－合并利润表", f"='分公司利润表'!B{wb._co[0]}+'分公司利润表'!B{wb._co[1]}"), ("发票：每家公司合计－客户、供应商合计（开账到本月，一年内才比）", None), ("往来余额合计－资产负债表", f"='往来余额'!F{308 + NDW - DW0}")), 45):
        cp(q, 44); ws.cell(q, 1).value = a; ws.cell(q, 2).value = b; ws.row_dimensions[q].height = ws.row_dimensions[44].height
    t, u = wb._inv; ws.cell(46, 2).value = f"=ROUND(SUMIFS(xf_amt,xf_ok,1,xf_mi,\"<=\"&末序)-'发票跟进'!C{t}+SUMIFS(jf_amt,jf_ok,1,jf_mi,\"<=\"&末序)-'发票跟进'!K{t},2)"; ws.cell(46, 1).value = '发票合计－【发票跟进】合计'
    red = PatternFill('solid', bgColor='FFFFC7CE')
    for r in (45, 46, 47): ws.cell(r, 2).number_format = ws.cell(40, 2).number_format
    ws.conditional_formatting.add('B45:B47', FormulaRule(formula=['ABS(N(B45))>0.005'], fill=red))
    # 目录
    d = {ws.cell(r, 1).value: r for r in range(48, 72) if ws.cell(r, 1).value}
    for r, s, tx in ((d['利润表'] + 1, '分公司利润表', '五家公司每家的利润（本月、本年、每个月），加起来等于合并的【利润表】'), (d['往来余额'] + 1, '发票跟进', '每家公司开出、收到的发票；哪个客户还没开票、哪个供应商还没给发票')):
        assert ws.cell(r, 1).value is None, (r, ws.cell(r, 1).value); cp(r, r - 1); ws.cell(r, 1).value = s; ws.cell(r, 2).value = tx; ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=6)
        ws.cell(r, 1).hyperlink = f"#'{s}'!A1"; ws.cell(r, 1)._style = copy.copy(ws.cell(r - 1, 1)._style); ws.row_dimensions[r].height = ws.row_dimensions[r - 1].height
    ws.print_area = f'A1:F{max(d.values()) + 0}'
