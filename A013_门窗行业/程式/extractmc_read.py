"""A013 门窗业：读 2026-11-13 上传的 4 个 Excel（只读，表名、表头、行数都有 assert）。

只适用那次上传：
- 门窗厂_前期投入及财务模板需求整理.xlsx：财务模板需求、前期投资整理、增资分配复核、手写原图
- 200325 / 201621 / 202020_PDF转电子表格.xlsx：统计表明细、登记表明细、转换说明、原页对照

读出来的每一行明细是一个 dict（src 行），后面 extractmc.py 再按原图核对的结果决定怎么记。
"""
import os
import re

from openpyxl import load_workbook

FILES = {
    'req': '门窗厂_前期投入及财务模板需求整理.xlsx',
    '200325': '200325_PDF转电子表格.xlsx',
    '201621': '201621_PDF转电子表格.xlsx',
    '202020': '202020_PDF转电子表格.xlsx',
}

SHEETS = {
    'req': ['财务模板需求', '手写原图', '前期投资整理', '增资分配复核'],
    '200325': ['统计表明细', '转换说明', '原页对照'],
    '201621': ['统计表明细', '登记表明细', '转换说明', '原页对照'],
    '202020': ['登记表明细', '转换说明', '原页对照'],
}

HDR_TJ = ['时间（原文）', '客户名称/摘要（原文）', '现金', '转账', '欠款', '营业额', '杂费工资支出',
          '进货材料支出', '备注', 'PDF页码', '原行号', '需核对事项', '原图跳转', '记录性质']
HDR_DJ = ['原表序号', '进货日期（原文）', '货号栏起写摘要（含跨栏）', '商品名称栏（跨栏已并前栏）', '规格栏原值',
          '数量栏原值', '单价栏原值', '金额栏原值', '供货商栏原值', '联系方式栏原值', '经手人栏原值', '备注栏原值',
          'PDF页码', '原行号', '需核对事项', '原图跳转', '记录性质']

# 每张明细表的行数（第 6 行起到最后一行）和原图页数
ROWS = {('200325', '统计表明细'): 359, ('201621', '统计表明细'): 26,
        ('201621', '登记表明细'): 852, ('202020', '登记表明细'): 132}
PAGES = {'200325': 29, '201621': 50, '202020': 8}


def _cell_text(v):
    if v is None:
        return ''
    if isinstance(v, float) and v.is_integer():
        return str(int(v))
    return str(v)


def _load(folder, key):
    path = os.path.join(folder, FILES[key])
    assert os.path.isfile(path), f'找不到上传文件：{path}'
    wb = load_workbook(path)
    assert wb.sheetnames == SHEETS[key], (key, wb.sheetnames)
    return wb


def read_detail(wb, f, sheet):
    """一张明细表 -> [src 行]。统计表 C..I 是金额栏，登记表 E..L。"""
    ws = wb[sheet]
    tj = sheet == '统计表明细'
    hdr = [c.value for c in ws[5]]
    assert hdr == (HDR_TJ if tj else HDR_DJ), (f, sheet, hdr)
    assert ws.max_row == 5 + ROWS[(f, sheet)], (f, sheet, ws.max_row)
    out = []
    for r in range(6, ws.max_row + 1):
        v = [ws.cell(r, c).value for c in range(1, len(hdr) + 1)]
        if tj:
            date_raw, summary = v[0], v[1]
            cells = {chr(65 + j): v[j] for j in range(2, 9) if v[j] not in (None, '')}
            page, line, check, nature, seq = v[9], v[10], v[11], v[13], None
            goods = None
        else:
            seq, date_raw, summary, goods = v[0], v[1], v[2], v[3]
            cells = {chr(65 + j): v[j] for j in range(4, 12) if v[j] not in (None, '')}
            page, line, check, nature = v[12], v[13], v[14], v[16]
        assert isinstance(page, int) and isinstance(line, int), (f, sheet, r, page, line)
        assert nature in ('明细', '汇总补记', '划掉记录'), (f, sheet, r, nature)
        link = v[15] if not tj else v[12]
        assert link is None or str(link).startswith('=HYPERLINK'), (f, sheet, r, link)
        for k, x in cells.items():
            if isinstance(x, str) and x.startswith('='):
                assert re.fullmatch(r'=[0-9.+]+', x), (f, sheet, r, k, x)
        out.append({
            'file': f, 'sheet': sheet, 'row': r, 'page': page, 'line': line, 'seq': seq,
            'date_raw': _cell_text(date_raw).strip(), 'summary': _cell_text(summary).strip(),
            'goods': _cell_text(goods).strip(), 'cells': cells,
            'check': _cell_text(check).strip(), 'nature': nature,
        })
    pages = sorted({x['page'] for x in out})
    assert pages[0] >= 1 and pages[-1] <= PAGES[f], (f, sheet, pages[:3], pages[-3:])
    return out


def read_notes(wb, f):
    """转换说明下半部分：页眉页脚补记（PDF页码、区域、原文）。"""
    ws = wb['转换说明']
    assert ws['A16'].value == 'PDF页码' and ws['B16'].value == '区域', f
    out = []
    for r in range(17, ws.max_row + 1):
        p, area, text = (ws.cell(r, c).value for c in (1, 2, 3))
        if p is None:
            continue
        out.append({'page': p, 'area': area, 'text': text})
    return out


def read_images(wb, f):
    ws = wb['原页对照']
    n = len(ws._images)
    assert n == PAGES[f], (f, n)
    return n


def read_requirement(wb):
    """需求表：投资明细、增资复核原文（只用来核对，投资口径按 extractmc.py 的固定数）。"""
    ws = wb['前期投资整理']
    assert [ws.cell(5, c).value for c in range(1, 11)] == [
        '投资编号', '管理归类', '出资方原称', '历史阶段', '资料金额（元）', '确认到账金额（待填）',
        '实际到账日（待填）', '来源', '金额状态', '提取及核对说明'], 'header 前期投资整理'
    inv = []
    for r in range(6, 11):
        inv.append({'id': ws.cell(r, 1).value, 'who': ws.cell(r, 3).value, 'stage': ws.cell(r, 4).value,
                    'amount': ws.cell(r, 5).value, 'source': ws.cell(r, 8).value,
                    'status': ws.cell(r, 9).value, 'note': ws.cell(r, 10).value})
    assert [x['id'] for x in inv] == ['TZ001', 'TZ002', 'TZ003', 'TZ004', 'TZ005'], inv
    assert [x['amount'] for x in inv] == [480000, 200000, 120000, 100000, 300000], inv
    uses = {ws.cell(r, 1).value: ws.cell(r, 3).value for r in range(18, 22)}
    assert uses == {'购厂金额': 648000, '当时剩余周转金': 152000, '原库存及相关购置': 528000,
                    '原投入90万元': 900000}, uses
    ws2 = wb['增资分配复核']
    rows = {ws2.cell(r, 1).value: [ws2.cell(r, c).value for c in range(2, 9)] for r in (6, 7)}
    assert rows['王'][0] == 60 and rows['王'][2:5] == [211765, 110000, 0] and rows['王'][6] == 101765, rows
    assert rows['韦'][0] == 25 and rows['韦'][2:5] == [88235, 15000, 8000] and rows['韦'][6] == 65235, rows
    ws3 = wb['财务模板需求']
    text = '\n'.join(str(ws3.cell(r, 1).value or '') for r in range(1, ws3.max_row + 1))
    assert '52.8万' in text and '管钱收付人' in text and '垫付报销人' in text, 'requirement text'
    imgs = len(wb['手写原图']._images)
    assert imgs == 3, imgs
    return {'investments': inv, 'uses': uses, 'raise': rows, 'requirement_text': text, 'images': imgs}


def read_all(folder):
    """读 4 个文件。返回 {'rows': [...], 'notes': {f: [...]}, 'req': {...}}。"""
    req = read_requirement(_load(folder, 'req'))
    rows, notes, images = [], {}, {}
    for f in ('200325', '201621', '202020'):
        wb = _load(folder, f)
        for sh in SHEETS[f]:
            if sh.endswith('明细'):
                rows += read_detail(wb, f, sh)
        notes[f] = read_notes(wb, f)
        images[f] = read_images(wb, f)
    return {'rows': rows, 'notes': notes, 'images': images, 'req': req}
