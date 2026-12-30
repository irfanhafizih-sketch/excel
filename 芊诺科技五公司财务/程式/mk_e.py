"""演唱会模板的录入本 → 芊诺科技录入本（加公司、管库存、进销项发票；资料清空后填实际数据）"""
import openpyxl, copy, json, re, sys, warnings, datetime as dt
warnings.filterwarnings('ignore')
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.formatting.rule import FormulaRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.utils import get_column_letter as L, column_index_from_string as N
from eng import *; from cfg import *
YEL, GRN, GRY = [PatternFill('solid', fgColor=c) for c in ('FFFFF7E0', 'FFE2EFDA', 'FFF2F2F2')]
RED = PatternFill('solid', bgColor='FFFFC7CE')
MSG0 = 178      # 新提示从第几号开始
MSG = ['公司不在【基础资料】⑤（算到共用）', '这个商品设了不管库存，货款请记【费用登记】', '注意：这个月这家公司这个人已经有一行了', '注意：发票上的公司抬头不是⑤里的公司', '注意：往来单位没登记这个名字（只看发票，不影响账）', '注意：这张发票前面已经贴过', '这个商品设了不管库存，不用做库存调整']
M = {k: MSG0 + i for i, k in enumerate(('co', 'stk', 'wage', 'inv_co', 'inv_dw', 'inv_dup', 'stk2'))}
END = {'资金台账': 638, '销售单': 479, '租赁单': 151, '采购入库': 81, '库存调整': 17, '资产登记': 18, '费用登记': 48, '往来调整': 15, '工资表': 55, '手工凭证': 25}
COCOL = {'资金台账': 8, '销售单': 3, '租赁单': 3, '费用登记': 6, '往来调整': 7, '工资表': 3, '手工凭证': 7}   # 公司插在第几列


def build(src, data, out=None):
    wb = openpyxl.load_workbook(src)
    n = {'资金台账': len(data['ZJ']), '销售单': len(data['XS']), '租赁单': len(data['ZL']), '费用登记': len(data['FY']), '工资表': len(data['GZ']), '手工凭证': len(data['SG']), '往来调整': len(data['WT']), '采购入库': 0, '库存调整': 0, '资产登记': len(data.get('ZC', []))}
    new = {s: 3 + n[s] + RES[s] for s in END}
    o = {s: dict(cols=[COCOL[s]] if s in COCOL else [], grow=[(1, 60, END[s], new[s] - END[s])]) for s in END}
    o['基础资料'] = dict(cols=[6, 7]); o['收支类别'] = dict(cols=[4]); o['商品'] = dict(cols=[10])
    o['往来单位'] = dict(cols=[12], grow=[(1, 60, 303, NDW - DW0)]); o['员工'] = dict(grow=[(1, 60, 43, NYG - YG0)])
    ops = Ops(o); apply(wb, ops)
    msg = wb['提示文字']
    for i, m in enumerate(MSG):
        msg.cell(MSG0 + 2 + i, 1).value = m
    # ── 清空旧资料、补行
    for s in ('收支类别', '商品', '往来单位', '员工', '期初余额'):
        ws = wb[s]; last = {'收支类别': 83, '商品': 103, '往来单位': 303, '员工': 43, '期初余额': 23}[s]; mc = ws.max_column
        for r in range(4, last + 1):
            for c in range(1, mc + 1):
                x = ws.cell(r, c)
                if not str(x.value or '').startswith('='): x.value = None
        end = {'往来单位': 3 + NDW, '员工': 3 + NYG}.get(s, last)
        copydown(ws, last, range(last + 1, end + 1), mc)
    for s in END:
        ws = wb[s]; last = END[s]; mc = ws.max_column
        src_r = last      # 最后一行一定是带公式的空行
        for c in range(1, mc + 1):
            v = ws.cell(src_r, c).value
            assert v is None or str(v).startswith('='), (s, c, v)
        end = new[s]
        if True:
            for (r, c) in [k for k in ws._cells if k[0] > max(end, 0) and k[0] <= last]:
                if r != src_r: del ws._cells[r, c]
        copydown(ws, src_r, [r for r in range(4, end + 1) if r != src_r], mc)
        if src_r > end:
            for c in range(1, mc + 1): ws._cells.pop((src_r, c), None)
        ws.max_used = end
    # ── 基础资料
    nm = lambda k, v: wb.defined_names.__setitem__(k, DefinedName(k, attr_text=v))
    b = wb['基础资料']
    put = lambda ws, r, c, v, like=None, fill=None: (setattr(ws.cell(r, c), 'value', v), like is not None and setattr(ws.cell(r, c), '_style', copy.copy(like._style)), fill is not None and setattr(ws.cell(r, c), 'fill', fill))
    b['B5'].value = NAME; b['B6'].value = dt.datetime(2026, 1, 1); b['B7'].value = '按收入分摊'; b['B8'].value = None; b['B9'].value = 30
    for r in range(4, 25): put(b, r, 6, None, b.cell(r, 5))
    b['F4'].value = '所属公司\n（空＝共用）'
    for r in range(4, 25): put(b, r, 8, None, b.cell(r, 7))
    b['H4'].value = '建账前银行余额（只对账用，不进账）'
    for r in range(5, 25):
        for c in (4, 5, 6, 7, 8, 9): b.cell(r, c).value = None
    put(b, 12, 1, '⑤ 公司（分公司利润表、发票按这里分）', b['A3'])
    if b['B3'].has_style: put(b, 12, 2, None, b['B3'])
    put(b, 13, 1, '公司简称★（别的表从下拉选）', b['A4']); put(b, 13, 2, '公司全称★（跟发票抬头一样）', b['B4']); b['B13'].alignment = copy.copy(b['A4'].alignment)
    for i in range(NCO):
        r = 14 + i; put(b, r, 1, data['co'][i] if i < len(data['co']) else None, b['B5']); put(b, r, 2, data['full'][data['co'][i]] if i < len(data['co']) else None, b['B5'])
    put(b, 13, 3, '税号（认发票用）', b['B4']); b.column_dimensions['C'].width = 24; b['C13'].alignment = copy.copy(b['A4'].alignment)
    for i in range(NCO): put(b, 14 + i, 3, data['tax'].get(data['co'][i]) if i < len(data['co']) else None, b['B5']); b.cell(14 + i, 3).number_format = '@'
    nm('公司税号', "'基础资料'!$C$14:$C$21"); nm('账户建账前', "'基础资料'!$H$5:$H$24")
    put(b, 22, 1, '分公司利润表里「共用」的成本、费用（空＝不分摊）', b['A7']); put(b, 22, 2, '按收入分摊', b['B7'])
    put(b, 23, 1, '=IF(SUMPRODUCT((LEN(A14:A21&"")>0)*(COUNTIF(A14:A21,A14:A21&"")>1))>0,"公司简称有重复的","")', b['A10'])
    b.column_dimensions['F'].width = 13; b.column_dimensions['B'].width = max(b.column_dimensions['B'].width or 0, 40)
    for r in range(14, 22): put(b, r, 34, f'={nmz(f"B{r}")}')       # AH 全称(用)
    dv = DataValidation(type='list', formula1='L_公司', allow_blank=True, showErrorMessage=False); b.add_data_validation(dv); dv.add('F5:F24')
    dv = DataValidation(type='list', formula1='"按收入分摊,不分摊"', allow_blank=True, showErrorMessage=False); b.add_data_validation(dv); dv.add('B22')
    b.column_dimensions['AH'].hidden = True
    for r in range(5, 25):
        put(b, r, 35, f'=IF(TRIM(F{r}&"")="",0,IFERROR(MATCH({esc(f"F{r}")},公司,0),0))')
    b['AI4'].value = '公司序'; b['AH13'].value = '全称(用)'; b.column_dimensions['AI'].hidden = True
    nm('公司', "'基础资料'!$A$14:$A$21"); nm('公司全称', "'基础资料'!$AH$14:$AH$21"); nm('账户公司序', "'基础资料'!$AI$5:$AI$24")
    nm('L_公司', "'提示文字'!$H$2:$H$10")
    msg['H1'].value = '公司下拉'; msg['H2'].value = '共用'
    for i in range(NCO): msg.cell(3 + i, 8).value = f"=IF(TRIM('基础资料'!$A${14 + i}&\"\")=\"\",\"\",TRIM('基础资料'!$A${14 + i}&\"\"))"
    nm('L_公司', "'提示文字'!$H$2:INDEX('提示文字'!$H$2:$H$10,1+MAX(1,COUNTIF('基础资料'!$A$14:$A$21,\"?*\")))")
    for r in range(8, 16):
        for c in ('N', 'O'):
            if not str(b[f'{c}{r}'].value or '').startswith('='): b[f'{c}{r}'].value = None
    b['N6'].value = '固定比例'; b['N7'].value = 0; b['O7'].value = 0
    for r, a in enumerate(data['acc'], 5):
        b.cell(r, 4).value, b.cell(r, 5).value, b.cell(r, 6).value, b.cell(r, 8).value, b.cell(r, 9).value = a
    # ── 收支类别：公司归属
    w = wb['收支类别']
    for r in range(3, 84): put(w, r, 4, None, w.cell(r, 3))
    w['D3'].value = '公司归属（费用、收入用；空＝共用）'; w.column_dimensions['D'].width = 12
    dv = DataValidation(type='list', formula1='"跟账户,共用"', allow_blank=True, showErrorMessage=False); w.add_data_validation(dv); dv.add('D4:D83')
    nc = w.max_column + 1; w.cell(3, nc).value = '跟账户码'; w.column_dimensions[L(nc)].hidden = True
    for r in range(4, 84): w.cell(r, nc).value = f'=IF(TRIM(D{r}&"")="跟账户",1,0)'
    nm('类别跟账户', f"'收支类别'!${L(nc)}$4:${L(nc)}$83")
    for r, x in enumerate(data['cats'], 4):
        for c, v in enumerate(x, 1):
            if v is not None: w.cell(r, c).value = v
    # ── 商品：管库存
    w = wb['商品']
    for r in range(3, 104): put(w, r, 10, None, w.cell(r, 9)); w.cell(r, 10).number_format = 'General'
    w['J3'].value = '管库存（填「否」＝不管库存、不跟踪归还）'; w.column_dimensions['J'].width = 13
    dv = DataValidation(type='list', formula1='"是,否"', allow_blank=True, showErrorMessage=False); w.add_data_validation(dv); dv.add('J4:J103')
    nc = w.max_column + 1; w.cell(3, nc).value = '管库存码'; w.column_dimensions[L(nc)].hidden = True
    for r in range(4, 104): w.cell(r, nc).value = f'=IF(TRIM(J{r}&"")="否",0,1)'
    nm('商品管库存', f"'商品'!${L(nc)}$4:${L(nc)}$103")
    for r, x in enumerate(data['goods'], 4):
        for c, v in x.items(): w[f'{c}{r}'].value = v
    # ── 往来单位、员工
    w = wb['往来单位']
    for r, x in enumerate(data['units'], 4):
        for c, v in x.items(): w[f'{c}{r}'].value = v
    nc = w.max_column + 1; w.cell(3, nc).value = '抬头(用)'; w.column_dimensions[L(nc)].hidden = True
    for r in range(4, 4 + NDW): w.cell(r, nc).value = f'={nmz(f"A{r}")}'
    nm('单位抬头', f"'往来单位'!${L(nc)}$4:${L(nc)}${3 + NDW}")
    assert '提示' in w['M3'].value, w['M3'].value
    for r in range(3, 4 + NDW): put(w, r, 12, w.cell(r, 12).value, w.cell(r, 11))
    w['L3'].value = '发票算到哪个单位\n（同一家用两个抬头才填）'; w.column_dimensions['L'].width = 28
    w.cell(3, nc + 1).value = '发票单位序'; w.column_dimensions[L(nc + 1)].hidden = True
    for r in range(4, 4 + NDW): w.cell(r, nc + 1).value = f'=IF(TRIM(A{r}&"")="",0,IF(TRIM(L{r}&"")="",{r - 3},IFERROR(MATCH({esc(f"L{r}")},单位,0),{r - 3})))'
    nm('发票单位序', f"'往来单位'!${L(nc + 1)}$4:${L(nc + 1)}${3 + NDW}")
    dv = DataValidation(type='list', formula1='=单位', allow_blank=True, showErrorMessage=False); w.add_data_validation(dv); dv.add(f'L4:L{3 + NDW}')
    w = wb['员工']
    for r, x in enumerate(data['staff'], 4):
        for c, v in x.items(): w[f'{c}{r}'].value = dt.datetime.fromisoformat(v) if c == 'J' else v
    # ── 录入表：公司栏、公司码、提示
    LAY = {}
    for s in END:
        ws = wb[s]; e = new[s]; mc = ws.max_column
        if s not in COCOL: continue
        cc = COCOL[s]; C = L(cc); ws.column_dimensions[C].width = 11
        put(ws, 3, cc, {'资金台账': '公司\n（淡绿＝自动，可改）', '费用登记': '公司\n（空＝共用）', '往来调整': '公司\n（空＝共用）', '手工凭证': '公司\n（损益科目；空＝共用）'}.get(s, '公司★\n（空＝共用）'), ws.cell(3, cc - 1))
        for r in (1, 2):
            if ws.cell(r, cc - 1).has_style: ws.cell(r, cc)._style = copy.copy(ws.cell(r, cc - 1)._style)
        H = mc + 1; ws.cell(3, H).value = '公司码'; ws.cell(3, H)._style = copy.copy(ws.cell(3, mc)._style); ws.column_dimensions[L(H)].hidden = True; ws.column_dimensions[L(H)].width = 13
        heads = {str(ws.cell(3, c).value).split('\n')[0]: L(c) for c in range(1, mc + 1)}
        has = heads['有内容']; tip = heads['问题提示']; LAY[s] = L(H)
        like = ws.cell(4, 4 if s != '资金台账' else 7)
        for r in range(4, e + 1):
            x = ws.cell(r, cc); x._style = copy.copy(like._style); x.number_format = 'General'
            if s == '资金台账':
                x.value = f'=IF(OR({heads["类型码"]}{r}=4,{heads["类型码"]}{r}=5),IF(INDEX(类别跟账户,{heads["类别序"]}{r})*MAX(0,{heads["账户序"]}{r})>0,IF(INDEX(账户公司序,{heads["账户序"]}{r})>0,INDEX(公司,INDEX(账户公司序,{heads["账户序"]}{r}))&"","共用"),"共用"),"")'
            else:
                x.fill = YEL
            ws.cell(r, H).value = f'=IF({has}{r}=0,0,IF(OR(TRIM({C}{r}&"")="",TRIM({C}{r}&"")="共用"),0,IFERROR(MATCH({esc(f"{C}{r}")},公司,0),-1)))'
            ws.cell(r, H)._style = copy.copy(ws.cell(r, mc)._style)
            t = ws[f'{tip}{r}']; f = t.value; h, x2 = f.split('INDEX(提示,1+', 1)
            m = re.search(r'\)(&"")?\)$', x2); assert m, f
            body = x2[:m.start()]
            assert body.count('(') == body.count(')'), body
            if s == '资金台账':
                k0 = heads['本账户余额'] + str(r); a0 = heads['账户序'] + str(r); assert f'N({k0})<-0.005' in body
                body = body.replace(f'N({k0})<-0.005', f'N({k0})+N(INDEX(账户建账前,MAX(1,{a0})))<-0.005')
            t.value = f'{h}INDEX(提示,1+IF({L(H)}{r}<0,{M["co"]},{body})){m[1] or ""})'
        dv = DataValidation(type='list', formula1='L_公司', allow_blank=True, showErrorMessage=False); ws.add_data_validation(dv); dv.add(f'{C}4:{C}{e}')
        if s in ('销售单', '租赁单', '工资表'):
            ws.conditional_formatting.add(f'{C}4:{C}{e}', FormulaRule(formula=[f'AND(${has}4=1,TRIM(${C}4&"")="")'], fill=RED))
    # 工资表：同一个人同一个月可以在两家公司各一行
    ws = wb['工资表']; hd = {str(ws.cell(3, c).value).split('\n')[0]: L(c) for c in range(1, ws.max_column + 1)}
    for r in range(4, new['工资表'] + 1):
        c = ws[f"{hd['查重键']}{r}"]; e_, m_ = hd['员工序'], hd['月序']
        assert c.value == f'=IF(AND({e_}{r}>0,{m_}{r}>0),{e_}{r}*1000+{m_}{r},0)', c.value
        c.value = f"=IF(AND({e_}{r}>0,{m_}{r}>0),({e_}{r}*1000+{m_}{r})*10+MAX(0,{LAY['工资表']}{r}),0)"
    # 不管库存的商品：采购入库、库存调整不收；租赁单状态不跟踪
    for s, k in (('采购入库', 'stk'), ('库存调整', 'stk2')):
        ws = wb[s]; hd = {str(ws.cell(3, c).value).split('\n')[0]: L(c) for c in range(1, ws.max_column + 1)}
        for r in range(4, new[s] + 1):
            g = hd['商品序'] + str(r); cond = f'IF({g}>0,INDEX(商品管库存,{g}),1)=0'
            t = ws[hd['问题提示'] + str(r)]; h, x2 = t.value.split('INDEX(提示,1+', 1); m = re.search(r'\)(&"")?\)$', x2)
            t.value = f'{h}INDEX(提示,1+IF({cond},{M[k]},{x2[:m.start()]})){m[1] or ""})'
            v = ws[hd['有效'] + str(r)]; v.value = f'=IF({cond},0,{v.value[1:]})'
    ws = wb['租赁单']; hd = {str(ws.cell(3, c).value).split('\n')[0]: L(c) for c in range(1, ws.max_column + 1)}; st = next(v for k, v in hd.items() if k.startswith('状态'))
    for r in range(4, new['租赁单'] + 1):
        t = ws[st + str(r)]; assert '"未归还"' in t.value; g = hd['商品序'] + str(r)
        t.value = t.value.replace('"未归还"', f'IF(INDEX(商品管库存,MAX(1,{g}))=0,"（不跟踪）","未归还")')
    # ── 填资料
    def fill(s, rows):
        ws = wb[s]
        for r, x in enumerate(rows, 4):
            for c, v in x.items():
                if v is not None and v != '': ws[f'{c}{r}'].value = v
    D = lambda s: dt.datetime.fromisoformat(s[:10])
    fill('资金台账', [dict(A=D(z['d']), C=z['memo'], D=z['cat'], E=z['u'], F=z['e'], H=z['co'], I=z['acc'], J=z['inn'], K=z['out'], M=z['peer'], N=z['note']) for z in data['ZJ']])
    fill('销售单', [dict(A=D(x['d']), C=x['co'], D=x['cu'], E=x['ev'], F=x['e'], G=x['p'], H=x['q'], I=x.get('pr'), J=x['amt'], K=x['note']) for x in data['XS']])
    fill('租赁单', [dict(A=D(x['d']), C=x['co'], D=x['cu'], E=x['ev'], F=x['e'], G=x['p'], H=x['q'], I=x.get('pr'), J=x['amt'], Q=x['note']) for x in data['ZL']])
    fill('费用登记', [dict(A=D(f['d']), C=f['u'], D=f['cat'], F=f['co'], G=f['amt'], I=f['memo'], J=f['note']) for f in data['FY']])
    fill('工资表', [dict(A=D(g['d']), C=g['co'], D=g['n'], E=g['base'] or 0, I=g['ded'], K=g['ss'] or 0, L=g['tax'], N=g['ssc'] or 0, O=g['note']) for g in data['GZ']])
    fill('手工凭证', [dict(A=D(g['d']), B=g['no'], C=g['memo'], D=g['km'], E=g['u'], F=g.get('seg'), H=g.get('dr'), I=g.get('cr'), J=g.get('note')) for g in data['SG']])
    for s in ('销项发票', '进项发票'): invoice(wb, s, data['INV'][s], M)
    settle(wb, new)
    for ws in wb:
        for a in ('A1',):
            v = ws[a].value
            if isinstance(v, str) and v.startswith('演唱会'): ws[a].value = v.replace('演唱会', NAME, 1)
        for row in ws.iter_rows(max_row=3, max_col=6):
            for x in row:
                if isinstance(x.value, str) and '【示范版' in x.value: x.value = None
    for s, ww in {'资金台账': dict(J=13.5, K=13.5, L=13.5, C=34, D=14, E=30, F=12, H=11, I=16, M=16, N=30), '销售单': dict(I=11.5, J=13, C=11, D=30, E=30, K=46), '租赁单': dict(C=11, D=30, E=30, Q=46), '费用登记': dict(G=13.5, C=30, D=16, I=46, J=26), '工资表': dict(C=11, D=14, O=30), '手工凭证': dict(C=40, E=34), '往来单位': dict(A=36, L=30), '基础资料': dict(H=15, I=30, C=24)}.items():
        for c, w in ww.items(): wb[s].column_dimensions[c].width = w
    wb['基础资料'].row_dimensions[4].height = 44
    if out: wb.save(out)
    return wb, ops, new, LAY


def invoice(wb, s, rows, M):
    """电子税务局导出的发票整块粘贴：A:S 19 栏，后面自动认公司、往来单位"""
    ref = wb['工资表']; ws = wb.create_sheet(s, wb.sheetnames.index('手工凭证')); ws.sheet_properties.tabColor = '002F75B5'
    e = 3 + len(rows) + RES[s]; out = s == '销项发票'
    H = INV + ['公司\n（自动）', '往来单位\n（自动认名字）', '问题提示', '有内容', '日期(用)', '月序', '公司码', '单位序', '价税(用)', '税额(用)', '有效', '红字']
    W = [6, 10, 11, 24, 22, 30, 22, 30, 19, 12, 11, 13, 15, 22, 11, 9, 9, 9, 18, 11, 26, 34] + [11] * 9
    ws['A1'].value = f'{NAME} · {s}（{"开出去的" if out else "收到的"}，从电子税务局导出来贴）'
    ws['A2'].value = f'电子税务局「税务数字账户 → 发票查询统计 → 全量发票查询」，选{"开具" if out else "取得"}发票，导出后打开「发票基础信息」：从第 2 行起选到最后一栏（备注），整块复制，在这里第一个空行的 A 栏「只粘贴值」。五家公司贴在同一张，公司按{"销方" if out else "购买方"}名称自动认；合计行、贴重复的会自动跳过。发票只用来跟进（报表本【发票跟进】），不影响利润。'
    for c in range(1, len(H) + 1):
        for r in (1, 2): ws.cell(r, c)._style = copy.copy(ref.cell(r, 1)._style)
        x = ws.cell(3, c); x.value = H[c - 1]; x._style = copy.copy(ref.cell(3, 1)._style); ws.column_dimensions[L(c)].width = W[c - 1]
        if c > 22: ws.column_dimensions[L(c)].hidden = True
    ws.row_dimensions[1].height = 26; ws.row_dimensions[2].height = 46; ws.row_dimensions[3].height = 36
    ws['A2'].alignment = Alignment(wrap_text=True, vertical='center'); ws.merge_cells('A2:N2')
    ws['AF2'].value = f'=MAX(3,SUMPRODUCT(MAX(($W$4:$W${e}=1)*ROW($W$4:$W${e}))))'; ws.column_dimensions['AF'].hidden = True
    ye, gr = ref['D4'], ref['B4']; own = 'F' if out else 'H'; oth = 'H' if out else 'F'; idc = 'E' if out else 'G'
    for r in range(4, e + 1):
        for c in range(1, 20):
            x = ws.cell(r, c); x._style = copy.copy(ye._style); x.number_format = '#,##0.00' if c in (10, 11, 12) else '@' if c in (1, 2, 3, 4, 5, 7) else 'General'; x.alignment = Alignment(vertical='center')
        for c in range(20, len(H) + 1): ws.cell(r, c)._style = copy.copy(gr._style); ws.cell(r, c).number_format = 'General'
        ws[f'X{r}'].number_format = 'yyyy-mm-dd'
        num = lambda a: f'IF(ISNUMBER({a}{r}),{a}{r},IFERROR(VALUE(SUBSTITUTE({a}{r}&"",",","")),0))'
        ws[f'W{r}'].value = f'=IF(AND(LEN({own}{r}&"")>0,LEN({oth}{r}&"")>0,LEN(L{r}&"")>0,LEFT(F{r}&"",4)<>"销方名称"),1,0)'
        ws[f'X{r}'].value = f'=IF(W{r}=0,0,IF(ISNUMBER(I{r}),INT(I{r}),IFERROR(DATE(VALUE(LEFT(I{r},4)),VALUE(MID(I{r},6,2)),VALUE(MID(I{r},9,2))),0)))'
        ws[f'Y{r}'].value = f'=IF(X{r}=0,0,(YEAR(X{r})-YEAR(开账日))*12+MONTH(X{r})-MONTH(开账日)+1)'
        ws[f'Z{r}'].value = f'=IF(W{r}=0,0,IFERROR(MATCH({nmz(f"{own}{r}")},公司全称,0),IFERROR(MATCH({idc}{r}&"",公司税号,0),IFERROR(MATCH({own}{r}&"",公司税号,0),0))))'
        ws[f'AA{r}'].value = f'=IF(W{r}=0,0,IFERROR(INDEX(发票单位序,MATCH({nmz(f"{oth}{r}")},单位抬头,0)),0))'
        ws[f'AB{r}'].value = f'=IF(W{r}=0,0,{num("L")})'
        ws[f'AC{r}'].value = f'=IF(W{r}=0,0,{num("K")})'
        ws[f'AD{r}'].value = f'=IF(AND(W{r}=1,X{r}>0,ISERROR(FIND("作废",O{r}&"")),IF(LEN(D{r}&C{r})>0,COUNTIFS($D$3:D{r},D{r}&"",$C$3:C{r},C{r}&"")<=1,TRUE)),1,0)'
        ws[f'AE{r}'].value = 0
        ws[f'T{r}'].value = f'=IF(Z{r}>0,INDEX(公司,Z{r})&"","")'
        ws[f'U{r}'].value = f'=IF(AA{r}>0,INDEX(单位,AA{r})&"","")'
        ws[f'V{r}'].value = f'=IF(W{r}=0,"",INDEX(提示,1+IF(X{r}=0,89,IF(Z{r}=0,{M["inv_co"]},IF(AND(AD{r}=0,ISERROR(FIND("作废",O{r}&""))),{M["inv_dup"]},IF(AA{r}=0,{M["inv_dw"] if out else 0},0)))))&"")'
        ws[f'AE{r}'].value = f'=IF(AND(V{r}<>"",LEFT(V{r},2)<>"注意",LEFT(V{r},1)<>"（"),1,0)'
    for r, x in enumerate(rows, 4):
        for c, v in enumerate(x, 1):
            if v not in (None, ''): ws.cell(r, c).value = v
    ws.freeze_panes = 'E4'; ws.auto_filter.ref = f'A3:V{e}'; ws.print_title_rows = '3:3'
    ws.page_setup.orientation = 'landscape'; ws.page_setup.paperSize = 9; ws.page_setup.fitToWidth = 1; ws.page_setup.fitToHeight = 0; ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
    src = wb['工资表'].conditional_formatting; tip = [x for x in src if any('注意' in (r.formula or [''])[0] for r in x.rules)][0]
    for rule in tip.rules:
        q = copy.copy(rule); q.formula = [re.sub(r'\$[A-Z]+4', '$V4', rule.formula[0])]; ws.conditional_formatting.add(f'V4:V{e}', q)
    ws.sheet_view.zoomScale = wb['工资表'].sheet_view.zoomScale


def settle(wb, new):
    """提示文字里的计数：加两张发票表、没选公司的行数"""
    ws = wb['提示文字']; f = lambda k: next(r for r in range(2, 140) if ws.cell(r, 3).value == k)
    r0 = 118; C = [('红字_', 'AE', '=COUNTIF({},1)'), ('注意_', 'V', '=COUNTIF({},"注意*")'), ('没公式_', None, None), ('已用_', 'W', '=COUNTIF({},1)')]
    r = r0
    for s in ('销项发票', '进项发票'):
        for k, c, q in C:
            ws.cell(r, 3).value = k + s
            ws.cell(r, 4).value = q.format(f"'{s}'!${c}$3:${c}$10000") if q else f"=SUMPRODUCT((LEN('{s}'!$L$3:$L$10000)>0)*(LEN('{s}'!$W$3:$W$10000&\"\")=0))"
            r += 1
    for s, cc, h in (('销售单', 'C', None), ('租赁单', 'C', None), ('工资表', 'C', None)):
        w = wb[s]; hd = {str(w.cell(3, c).value).split('\n')[0]: L(c) for c in range(1, w.max_column + 1)}
        ws.cell(r, 3).value = '没选公司_' + s; k = hd['有内容']; ws.cell(r, 4).value = f"=COUNTIFS('{s}'!${k}$3:${k}$10000,1,'{s}'!$C$3:$C$10000,\"\")"; r += 1
    ws.cell(r, 3).value = '分摊方式_公司'; ws.cell(r, 4).value = "=IF(TRIM('基础资料'!$B$22&\"\")=\"按收入分摊\",1,0)"
