"""Move the data of her 2026-10-28 workbook (A048/原版/A048_财务与项目一体化管理系统-2026.10.28.xlsx) into the new entry book:
合同台账, 资金流水 (dropped columns: 费用一级/二级/四级, 归类状态, 经办人), 销项发票明细 (written as an export block so the new
paste-in sheet reads it), 产值确认, 期初余额. 基础资料 comes from presets48 (her lists + the new 对照表); check_lists() says what of
her lists is not in it. Only for that upload (row numbers and headers are checked)."""
import os
import sys
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
from openpyxl import load_workbook
from layout48 import *
from presets48 import *


def _v(x):
    if isinstance(x, str):
        x = x.strip()
        return x if x != '' else None
    return x


def read(path):
    wb = load_workbook(path)
    d = {}
    ws = wb['合同台账']
    assert ws['B2'].value == '项目名称' and ws['T2'].value == '押金' and ws['AD2'].value == '启用状态'
    keys = dict(name='B', cus='C', subj='D', owner='E', btype='F', nature='G', ptype='H', status='I', sign='J', syear='M', amt='N',
                final='O', rate='P', rmode='R', mfee='S', wr='U', wm='V', acc='W', c1='Y', c2='Z', c3='AA', mgr='AB', note='AC', on='AD')
    d['ht'] = []
    for r in range(3, ws.max_row + 1):
        if _v(ws[f'B{r}'].value) is None:
            continue
        assert all(_v(ws[f'{c}{r}'].value) is None for c in ('K', 'L', 'T')), r      # 开工/交付、预计完工、押金都是空的
        d['ht'].append({k: _v(ws[f'{c}{r}'].value) for k, c in keys.items()})
    ws = wb['资金流水']
    hdr = [ws.cell(2, c).value for c in range(1, 25)]
    assert hdr[:6] == ['序号', '日期', '凭证号', '资金账户', '项目名称', '成本分类'] and hdr[16] == '业务性质' and hdr[21] == '归类状态'
    d['zj'] = []
    for r in range(3, ws.max_row + 1):
        if ws[f'B{r}'].value is None:
            continue
        g = lambda c: _v(ws[f'{c}{r}'].value)
        l3 = g('I')
        if l3 is None and g('H') in {t[0] for t in LEVEL3}:
            l3 = g('H')                                   # 只有二级、没有三级的（手续费、分包）
        d['zj'].append(dict(row=r, date=g('B'), vno=g('C'), acct=g('D'), proj=g('E'), cat=g('F'), l1=g('G'), l2=g('H'), l3=l3,
                            l3_old=g('I'), l4=g('J'), dept=g('K'), unit=g('L'), memo=g('M'), inc=g('N'), out=g('O'), biz=g('Q'),
                            cost=g('S'), link=g('T'), inv=g('U'), state=g('V'), who=g('W'), note=g('X')))
    ws = wb['销项发票明细']
    assert ws['B2'].value == '开票日期' and ws['M2'].value == '不含税金额' and ws['O2'].value == '税额'
    d['xx'] = []
    for r in range(3, ws.max_row + 1):
        if ws[f'B{r}'].value is None:
            continue
        g = lambda c: _v(ws[f'{c}{r}'].value)
        assert g('F') is None and g('G') is None             # 迁移行没有发票代码、号码
        d['xx'].append(dict(date=g('B'), proj=g('C'), buyer=g('D'), kind=g('E'), goods=g('H'), amt=g('M'), rate=g('N'), tax=g('O'),
                            rel=g('Q'), note=g('R')))
    ws = wb['进项发票明细']
    assert all(ws[f'B{r}'].value is None for r in range(3, ws.max_row + 1))
    ws = wb['购销业务明细']
    assert all(ws[f'B{r}'].value is None for r in range(3, ws.max_row + 1))
    ws = wb['产值确认']
    assert ws['F2'].value == '本期完成产值(含税)'
    d['cz'] = []
    for r in range(3, ws.max_row + 1):
        if ws[f'B{r}'].value is None:
            continue
        g = lambda c: _v(ws[f'{c}{r}'].value)
        d['cz'].append(dict(date=g('B'), proj=g('C'), amt=g('F'), prog=g('K'), basis=g('N'), who=g('O'), note=g('P')))
    ws = wb['期初余额']
    assert ws['B2'].value == '余额类别' and ws['H2'].value == '期初截止日期'
    d['qc'] = []
    for r in range(3, ws.max_row + 1):
        if ws[f'B{r}'].value is None:
            continue
        g = lambda c: _v(ws[f'{c}{r}'].value)
        d['qc'].append(dict(type=g('B'), obj=g('C'), proj=g('D'), item=g('E'), qty=g('F'), amt=g('G'), cut=g('H'), note=g('I')))
    ws = wb['基础资料']
    lists = {}
    for c in range(1, 31):
        h = ws.cell(2, c).value
        lists[h] = [ws.cell(r, c).value for r in range(3, ws.max_row + 1) if ws.cell(r, c).value not in (None, '')]
    d['lists'] = lists
    ws = wb['首页']
    d['home'] = {k: ws[c].value for k, c in (('start', 'C4'), ('end', 'C5'), ('year', 'C6'), ('proj', 'C7'), ('add', 'C11'),
                                             ('stamp', 'C12'), ('water', 'C13'), ('cit', 'C14'))}
    return d


def check_lists(d):
    """what of her 基础资料 is not in the new one (printed by build)"""
    L = d['lists']
    out = []
    units = {u[0] for u in UNITS}
    for h, new in [('项目名称', None), ('项目状态', LIST_VALUES['项目状态']), ('客户/业主', units), ('供应商/往来单位', units),
                   ('资金账户', [a[0] for a in ACCOUNTS]), ('成本分类', [c[0] for c in COST_CATS]), ('费用三级', [t[0] for t in LEVEL3]),
                   ('部门', LIST_VALUES['部门']), ('项目性质', LIST_VALUES['项目性质']), ('项目类型', LIST_VALUES['项目类型']),
                   ('合同主体', LIST_VALUES['合同主体']), ('税率', LIST_VALUES['税率']), ('业务性质', [b[0] for b in BIZ]),
                   ('库存业务类型', LIST_VALUES['交付/去向']), ('收入确认方式', LIST_VALUES['收入确认方式']),
                   ('发票情况', LIST_VALUES['发票情况']), ('启用状态', LIST_VALUES['启用状态']), ('经办/负责人', units),
                   ('是否计入成本', LIST_VALUES['是否']), ('应收应付关联', LIST_VALUES['应收应付关联']),
                   ('索赔扣款类别', LIST_VALUES['索赔扣款类别']), ('业务类型', [b[0] for b in BTYPES]),
                   ('余额类别', LIST_VALUES['余额类别']), ('索赔状态', LIST_VALUES['索赔状态'])]:
        if new is None:
            proj = {h_['name'] for h_ in d['ht']} | set(LIST_VALUES['其他核算项目'])
            miss = [x for x in L[h] if x not in proj]
        else:
            miss = [x for x in L[h] if x not in new]
        if miss:
            out.append(f'{h}: {miss}')
    tax = [round(float(x), 6) for x in L['税率']]
    assert tax == [round(float(x), 6) for x in LIST_VALUES['税率']], tax
    for k in ('add', 'stamp', 'water', 'cit'):
        assert abs(d['home'][k] - SETTINGS[k]) < 1e-12, (k, d['home'][k])
    return out


def apply(wb, d):
    """write her rows into the entry book built by entry48.build_entry()"""
    ws = wb[HT]
    for i, h in enumerate(d['ht']):
        r = R0 + i
        for k, v in h.items():
            ws[f'{HTc[k]}{r}'] = v
    ws = wb[ZJ]
    for i, z in enumerate(d['zj']):
        r = R0 + i
        for k in ('date', 'vno', 'acct', 'unit', 'memo', 'inc', 'out', 'proj', 'l3', 'cat', 'dept', 'biz', 'cost', 'link', 'inv', 'note'):
            ws[f'{ZJc[k]}{r}'] = z[k]
    ws = wb[XX]
    for j, h in enumerate(FP_HEADER):
        ws.cell(R0, 1 + j, h)
    for i, x in enumerate(d['xx']):
        r = R0 + 1 + i
        total = round((x['amt'] or 0) + (x['tax'] or 0), 2)
        row = {'序号': i + 1, '数电发票号码': f'迁移{i + 1:02d}', '购买方名称': x['buyer'], '开票日期': x['date'], '金额': x['amt'],
               '税额': x['tax'], '价税合计': total, '发票票种': x['kind'], '发票状态': '正常', '是否正数发票': '是',
               '备注': f"{x['note']}（{x['rel']}；{x['goods']}；税率{round(x['rate'] * 100)}%）"}
        for j, h in enumerate(FP_HEADER):
            if h in row:
                ws.cell(r, 1 + j, row[h])
        ws[f'{XXc["proj"]}{r}'] = x['proj']
    ws = wb[CZ]
    for i, z in enumerate(d['cz']):
        r = R0 + i
        for k in ('date', 'proj', 'amt', 'basis', 'who', 'note'):
            ws[f'{CZc[k]}{r}'] = z[k]
        if z['prog'] is not None:
            ws[f'{CZc["prog"]}{r}'] = z['prog']
    ws = wb[QC]
    for i, z in enumerate(d['qc']):
        r = R0 + i
        for k in ('type', 'obj', 'proj', 'item', 'qty', 'amt', 'cut', 'note'):
            ws[f'{QCc[k]}{r}'] = z[k]


if __name__ == '__main__':
    d = read(sys.argv[1])
    print({k: len(v) for k, v in d.items() if isinstance(v, list)})
    print('\n'.join(check_lists(d)) or 'lists ok')
    for z in d['zj']:
        if z['l3'] != z['l3_old']:
            print('三级 from 二级:', z['row'], z['l2'], '->', z['l3'])
